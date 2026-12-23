import type { Node as PMNode } from 'prosemirror-model';
import { Step } from 'prosemirror-transform';
import * as vscode from 'vscode';
import { DocxFile } from '../model/DocxFile';
import type { DocPayload } from '../shared/messages';
import { schema } from '../shared/schema';

/** What the document needs from the editor showing it. */
export interface View {
  /** Resolves once every change made in the editor so far has arrived here. */
  flush(): Promise<void>;
  history(op: 'undo' | 'redo'): Promise<void>;
  /** Shows the document again from scratch (after a revert). */
  reload(): void;
  requestDoc(): void;
  dirtyChanged(): void;
}

/**
 * The extension host's copy of a document. The webview edits its own copy and
 * sends every change here as steps, so saving never depends on the webview.
 */
export class WordDocument implements vscode.CustomDocument {
  static async create(uri: vscode.Uri, backupId: string | undefined): Promise<WordDocument> {
    const data = await vscode.workspace.fs.readFile(backupId ? vscode.Uri.parse(backupId) : uri);
    return new WordDocument(uri, await DocxFile.load(data), !!backupId);
  }

  /** Bumped when the content is replaced; changes made against older content are ignored. */
  epoch = 1;
  /** Steps applied since the epoch began. */
  private version = 0;
  view: View | undefined;

  private doc: PMNode;
  /** The content on disk; undefined after restoring a backup of unsaved work. */
  private saved: PMNode | undefined;
  private _dirty: boolean;
  private ignoreWatcherUntil = 0;
  private readonly watcher: vscode.FileSystemWatcher | undefined;
  private readonly _onEdit = new vscode.EventEmitter<void>();
  /** A new undoable edit was made. */
  readonly onEdit = this._onEdit.event;
  private readonly _onDispose = new vscode.EventEmitter<void>();
  readonly onDidDispose = this._onDispose.event;

  private constructor(readonly uri: vscode.Uri, private file: DocxFile, restored: boolean) {
    this.doc = file.doc;
    this.saved = restored ? undefined : file.doc;
    this._dirty = restored;
    if (uri.scheme === 'file') {
      const name = uri.path.split('/').pop()!.replace(/[[\]{}*?]/g, '[$&]');
      this.watcher = vscode.workspace.createFileSystemWatcher(new vscode.RelativePattern(vscode.Uri.joinPath(uri, '..'), name), false, false, true);
      this.watcher.onDidChange(() => this.onDiskChange());
      this.watcher.onDidCreate(() => this.onDiskChange()); // some programs replace the file
    }
  }

  get isProtected() {
    return this.file.isProtected;
  }
  get dirty() {
    return this._dirty;
  }
  set dirty(v: boolean) {
    if (v === this._dirty) return;
    this._dirty = v;
    this.view?.dirtyChanged();
  }
  get content(): PMNode {
    return this.doc;
  }
  payload(): DocPayload {
    return this.file.payload(this.doc);
  }

  dispose(): void {
    this.watcher?.dispose();
    this._onDispose.fire();
    this._onDispose.dispose();
    this._onEdit.dispose();
  }

  applySteps(epoch: number, version: number, steps: unknown[], group: boolean): void {
    if (epoch !== this.epoch) return;
    if (version !== this.version) {
      this.view?.requestDoc();
      return;
    }
    try {
      let doc = this.doc;
      for (const s of steps) {
        const r = Step.fromJSON(schema, s).apply(doc);
        if (!r.doc) throw new Error(r.failed ?? 'step failed');
        doc = r.doc;
      }
      this.doc = doc;
      this.version += steps.length;
    } catch (e) {
      console.error('[Word Reader] out of step with the editor, asking for the whole document', e);
      this.view?.requestDoc();
    }
    if (group) this._onEdit.fire();
    else if (steps.length) this.dirty = true;
  }

  /** Replaces the content with the editor's copy, after a failed step. */
  setDoc(epoch: number, json: unknown): void {
    if (epoch !== this.epoch) return;
    this.doc = schema.nodeFromJSON(json);
    this.epoch++;
    this.version = 0;
  }

  /** Undoes or redoes in the editor, which sends back the resulting steps. */
  async history(op: 'undo' | 'redo'): Promise<void> {
    await this.view?.history(op);
    this.dirty = !this.saved || !this.doc.eq(this.saved);
  }

  async bytes(): Promise<Uint8Array> {
    await this.view?.flush();
    return this.file.serialize(this.doc);
  }

  async saveAs(target: vscode.Uri, token?: vscode.CancellationToken): Promise<void> {
    const data = await this.bytes();
    const content = this.doc;
    if (token?.isCancellationRequested) return;
    const same = target.toString() === this.uri.toString();
    if (same) this.ignoreWatcherUntil = Infinity;
    try {
      await vscode.workspace.fs.writeFile(target, data);
    } finally {
      if (same) this.ignoreWatcherUntil = Date.now() + 2000;
    }
    if (same) {
      this.saved = content;
      this.dirty = this.doc !== content;
    }
  }

  async revert(): Promise<void> {
    this.file = await DocxFile.load(await vscode.workspace.fs.readFile(this.uri));
    this.doc = this.saved = this.file.doc;
    this.epoch++;
    this.version = 0;
    this.dirty = false;
    this.view?.reload();
  }

  /** Reload when another program saves the file and there is nothing to lose here. */
  private async onDiskChange() {
    if (Date.now() < this.ignoreWatcherUntil) return;
    if (this._dirty) return this.warnConflict();
    try {
      const { size } = await vscode.workspace.fs.stat(this.uri);
      if (size) await this.revert();
    } catch {
      /* may be half written; the next change event tries again */
    }
  }

  private warned = false;
  private async warnConflict() {
    if (this.warned) return;
    this.warned = true;
    const name = this.uri.path.split('/').pop();
    const reload = 'Discard My Changes and Reload';
    const choice = await vscode.window.showWarningMessage(`${name} was changed by another program while you have unsaved changes. Saving here will overwrite that version.`, reload);
    this.warned = false;
    if (choice !== reload) return;
    await vscode.commands.executeCommand('vscode.open', this.uri);
    await vscode.commands.executeCommand('workbench.action.files.revert');
  }
}
