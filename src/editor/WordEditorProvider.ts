import * as vscode from 'vscode';
import { UserError } from '../model/DocxFile';
import type { ToHost, ToWebview } from '../shared/messages';
import { WordDocument, type View } from './WordDocument';

const IMAGE_MIME: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' };

const settings = () => {
  const cfg = vscode.workspace.getConfiguration('wordReader');
  return { paper: cfg.get('paperMode', true), spellcheck: cfg.get('spellCheck', false) };
};

export class WordEditorProvider implements vscode.CustomEditorProvider<WordDocument> {
  static readonly viewType = 'wordReader.document';

  static register(context: vscode.ExtensionContext): { provider: WordEditorProvider; disposable: vscode.Disposable } {
    const provider = new WordEditorProvider(context);
    return {
      provider,
      disposable: vscode.window.registerCustomEditorProvider(WordEditorProvider.viewType, provider, {
        webviewOptions: { retainContextWhenHidden: true },
        supportsMultipleEditorsPerDocument: false,
      }),
    };
  }

  private readonly _onDidChange = new vscode.EventEmitter<vscode.CustomDocumentEditEvent<WordDocument>>();
  readonly onDidChangeCustomDocument = this._onDidChange.event;

  /** Open documents and how to reach their webviews. */
  readonly docs = new Map<string, WordDocument>();
  private readonly posts = new Map<WordDocument, (m: ToWebview) => void>();
  private active: WordDocument | undefined;

  constructor(private readonly context: vscode.ExtensionContext) {}

  /** Sends a command to the active document's editor. */
  command(name: string, arg?: string): void {
    if (this.active) this.posts.get(this.active)?.({ type: 'command', name, arg });
  }

  async openCustomDocument(uri: vscode.Uri, open: vscode.CustomDocumentOpenContext): Promise<WordDocument> {
    await this.confirmLargeFile(uri);
    let doc: WordDocument;
    try {
      doc = await WordDocument.create(uri, open.backupId);
    } catch (e) {
      if (!(e instanceof UserError)) console.error('[Word Reader]', e);
      throw e;
    }
    const key = uri.toString();
    this.docs.set(key, doc);
    doc.onEdit(() => {
      doc.dirty = true;
      this._onDidChange.fire({
        document: doc,
        undo: () => doc.history('undo'),
        redo: () => doc.history('redo'),
      });
    });
    doc.onDidDispose(() => {
      if (this.docs.get(key) === doc) this.docs.delete(key);
      this.posts.delete(doc);
      if (this.active === doc) this.active = undefined;
    });
    return doc;
  }

  private async confirmLargeFile(uri: vscode.Uri) {
    const limitMb = vscode.workspace.getConfiguration('wordReader').get<number>('maxFileSizeMB', 50);
    const { size } = await vscode.workspace.fs.stat(uri);
    if (limitMb > 0 && size > limitMb * 1024 * 1024) {
      const open = 'Open Anyway';
      const choice = await vscode.window.showWarningMessage(
        `This file is ${(size / 1024 / 1024).toFixed(0)} MB. Opening it may be slow and use a lot of memory.`,
        { modal: true },
        open,
      );
      if (choice !== open) throw new Error('Opening cancelled: file is larger than wordReader.maxFileSizeMB.');
    }
  }

  async resolveCustomEditor(doc: WordDocument, panel: vscode.WebviewPanel): Promise<void> {
    const webview = panel.webview;
    webview.options = {
      enableScripts: true,
      localResourceRoots: [vscode.Uri.joinPath(this.context.extensionUri, 'dist'), vscode.Uri.joinPath(this.context.extensionUri, 'media')],
    };

    const post = (m: ToWebview) => void webview.postMessage(m);
    this.posts.set(doc, post);
    const readOnly = vscode.workspace.fs.isWritableFileSystem(doc.uri.scheme) === false;

    // Requests waiting for the webview's answer
    let seq = 0;
    let ready = false;
    const waiting = new Map<number, () => void>();
    const ask = (msg: (id: number) => ToWebview) =>
      new Promise<void>((resolve) => {
        if (!ready) return resolve();
        const id = ++seq;
        const timer = setTimeout(() => done(), 3000);
        const done = () => {
          clearTimeout(timer);
          waiting.delete(id);
          resolve();
        };
        waiting.set(id, done);
        post(msg(id));
      });

    const init = () => {
      ready = true;
      post({
        type: 'init', epoch: doc.epoch, fileName: doc.uri.path.split('/').pop() ?? '',
        readOnly: readOnly || doc.isProtected, dirty: doc.dirty, settings: settings(), payload: doc.payload(),
      });
    };
    const view: View = {
      flush: () => ask((id) => ({ type: 'flush', id })),
      history: (op) => ask((id) => ({ type: 'history', op, id })),
      reload: () => ready && init(),
      requestDoc: () => post({ type: 'resync' }),
      dirtyChanged: () => post({ type: 'dirty', dirty: doc.dirty }),
    };
    doc.view = view;

    const syncActive = () => {
      if (panel.active) this.active = doc;
      else if (this.active === doc) this.active = undefined;
    };
    syncActive();

    const disposables = [
      panel.onDidChangeViewState(syncActive),
      vscode.workspace.onDidChangeConfiguration((e) => {
        if (e.affectsConfiguration('wordReader')) post({ type: 'settings', settings: settings() });
      }),
      webview.onDidReceiveMessage(async (m: ToHost) => {
        try {
          switch (m.type) {
            case 'ready':
              init();
              break;
            case 'steps':
              doc.applySteps(m.epoch, m.version, m.steps, m.group);
              break;
            case 'flushed':
              waiting.get(m.id)?.();
              break;
            case 'doc':
              // The editor's copy is the one the user sees: take it and carry on from there.
              doc.setDoc(m.epoch, m.doc);
              init();
              break;
            case 'save':
              await vscode.commands.executeCommand('workbench.action.files.save');
              break;
            case 'undo':
            case 'redo':
              await vscode.commands.executeCommand(m.type);
              break;
            case 'setPaper':
              await vscode.workspace.getConfiguration('wordReader').update('paperMode', m.on, vscode.ConfigurationTarget.Global);
              break;
            case 'openLink':
              if (/^(https?|mailto|tel|ftp):/i.test(m.href)) await vscode.env.openExternal(vscode.Uri.parse(m.href, true));
              break;
            case 'pickImage':
              await this.pickImage(post);
              break;
            case 'info':
              void vscode.window.showInformationMessage(m.message);
              break;
          }
        } catch (e) {
          void vscode.window.showErrorMessage(`Word Reader: ${e instanceof Error ? e.message : String(e)}`);
        }
      }),
    ];
    panel.onDidDispose(() => {
      disposables.forEach((d) => d.dispose());
      waiting.forEach((done) => done());
      ready = false;
      if (doc.view === view) doc.view = undefined;
      this.posts.delete(doc);
      if (this.active === doc) this.active = undefined;
    });
    webview.html = this.html(webview);
  }

  private async pickImage(post: (m: ToWebview) => void) {
    const [uri] = (await vscode.window.showOpenDialog({ title: 'Insert Picture', openLabel: 'Insert', filters: { Pictures: Object.keys(IMAGE_MIME) } })) ?? [];
    if (!uri) return;
    const mime = IMAGE_MIME[uri.path.split('.').pop()!.toLowerCase()];
    if (!mime) throw new Error('Only PNG, JPEG, GIF and BMP pictures can be inserted.');
    const data = await vscode.workspace.fs.readFile(uri);
    if (data.length > 30 * 1024 * 1024) throw new Error('This picture is larger than 30 MB.');
    post({ type: 'image', name: uri.path.split('/').pop()!, dataUri: `data:${mime};base64,${Buffer.from(data).toString('base64')}` });
  }

  // -------------------------------------------------------------------------
  // Saving

  async saveCustomDocument(doc: WordDocument, token: vscode.CancellationToken): Promise<void> {
    await doc.saveAs(doc.uri, token);
  }
  async saveCustomDocumentAs(doc: WordDocument, target: vscode.Uri, token: vscode.CancellationToken): Promise<void> {
    await doc.saveAs(target, token);
  }
  async revertCustomDocument(doc: WordDocument): Promise<void> {
    await doc.revert();
  }
  async backupCustomDocument(doc: WordDocument, ctx: vscode.CustomDocumentBackupContext): Promise<vscode.CustomDocumentBackup> {
    const data = await doc.bytes();
    await vscode.workspace.fs.createDirectory(vscode.Uri.joinPath(ctx.destination, '..'));
    await vscode.workspace.fs.writeFile(ctx.destination, data);
    return {
      id: ctx.destination.toString(),
      delete: () => void vscode.workspace.fs.delete(ctx.destination).then(undefined, () => undefined),
    };
  }

  private html(webview: vscode.Webview): string {
    const asset = (...p: string[]) => webview.asWebviewUri(vscode.Uri.joinPath(this.context.extensionUri, ...p));
    const nonce = [...crypto.getRandomValues(new Uint8Array(16))].map((b) => b.toString(16).padStart(2, '0')).join('');
    return /* html */ `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data: blob:; style-src ${webview.cspSource} 'unsafe-inline'; font-src ${webview.cspSource}; script-src 'nonce-${nonce}';">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <link rel="stylesheet" href="${asset('media', 'styles.css')}">
  <title>Word Reader</title>
</head>
<body>
  <div id="app"></div>
  <script nonce="${nonce}" src="${asset('dist', 'webview.js')}"></script>
</body>
</html>`;
  }
}
