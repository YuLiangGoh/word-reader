// Runs inside VS Code. Minimal runner: no mocha needed.
import * as assert from 'node:assert';
import { copyFileSync } from 'node:fs';
import * as vscode from 'vscode';
import type { WordEditorProvider } from '../../src/editor/WordEditorProvider';
import { DocxFile } from '../../src/model/DocxFile';

const wait = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function until(what: string, ok: () => boolean | Promise<boolean>) {
  for (let i = 0; i < 80; i++) {
    if (await ok()) return;
    await wait(100);
  }
  throw new Error(`Timed out waiting for: ${what}`);
}

export async function run(): Promise<void> {
  const ws = vscode.workspace.workspaceFolders![0].uri;
  const ext = vscode.extensions.all.find((e) => e.packageJSON.name === 'word-reader')!;
  const { provider } = (await ext.activate()) as { provider: WordEditorProvider };
  const file = (n: string) => vscode.Uri.joinPath(ws, n);
  const onDisk = async (u: vscode.Uri) => (await DocxFile.load(await vscode.workspace.fs.readFile(u))).doc.textContent;
  const tab = () => vscode.window.tabGroups.activeTabGroup.activeTab;
  const doc = (u: vscode.Uri) => provider.docs.get(u.toString())!;
  const open = async (u: vscode.Uri) => {
    await vscode.commands.executeCommand('vscode.open', u);
    await until(`${u.path} to open`, () => tab()?.input instanceof vscode.TabInputCustom && !!doc(u)?.view);
    await wait(700); // the webview loads and asks for the document
  };
  const type = async (u: vscode.Uri, text: string) => {
    provider.command('type', text);
    await until('typed text to arrive', () => doc(u).content.textContent.includes(text));
  };
  const check = async (name: string, fn: () => Promise<void>) => {
    try {
      await fn();
      console.log(`✓ ${name}`);
    } catch (e) {
      console.log(`✗ ${name}`);
      throw e;
    }
  };
  const simple = file('simple.docx');

  await check('docx and docm open in Word Reader by default', async () => {
    for (const n of ['sample.docx', 'macros.docm']) {
      await open(file(n));
      assert.strictEqual((tab()!.input as vscode.TabInputCustom).viewType, 'wordReader.document');
    }
  });

  await check('an edit marks the tab unsaved, and Auto Save leaves the file alone', async () => {
    await open(simple);
    await type(simple, 'EDIT-1 ');
    await until('dirty tab', () => tab()!.isDirty);
    await wait(1500); // auto save is set to 200 ms
    assert.ok(tab()!.isDirty, 'still unsaved');
    assert.ok(!(await onDisk(simple)).includes('EDIT-1'), 'not written');
  });

  await check('Auto Save on focus change leaves it alone too', async () => {
    const cfg = vscode.workspace.getConfiguration('files');
    await cfg.update('autoSave', 'onFocusChange', vscode.ConfigurationTarget.Global);
    await open(file('macros.docm'));
    await wait(500);
    assert.ok(!(await onDisk(simple)).includes('EDIT-1'), 'not written');
    await cfg.update('autoSave', 'afterDelay', vscode.ConfigurationTarget.Global);
    await open(simple);
    await wait(1000);
    assert.ok(tab()!.isDirty && !(await onDisk(simple)).includes('EDIT-1'), 'still not written');
  });

  await check('saving writes the file and clears the mark', async () => {
    await vscode.commands.executeCommand('workbench.action.files.save');
    await until('clean tab', () => !tab()!.isDirty);
    assert.ok((await onDisk(simple)).includes('EDIT-1'));
    assert.ok(!doc(simple).dirty);
  });

  await check('typing right after a save marks it unsaved again', async () => {
    await type(simple, 'EDIT-2 ');
    await until('dirty tab', () => tab()!.isDirty);
  });

  await check('undo and redo go through VS Code', async () => {
    await vscode.commands.executeCommand('undo');
    await until('undo', () => !doc(simple).content.textContent.includes('EDIT-2'));
    await until('clean after undoing to the saved state', () => !tab()!.isDirty && !doc(simple).dirty);
    await vscode.commands.executeCommand('redo');
    await until('redo', () => doc(simple).content.textContent.includes('EDIT-2'));
    assert.ok(tab()!.isDirty);
  });

  await check('revert goes back to the file on disk', async () => {
    await vscode.commands.executeCommand('workbench.action.files.revert');
    await until('revert', () => !doc(simple).content.textContent.includes('EDIT-2'));
    assert.ok(!tab()!.isDirty);
    await wait(500);
    await type(simple, 'EDIT-3 '); // and the editor still works
    await vscode.commands.executeCommand('workbench.action.files.revert');
    await until('revert', () => !doc(simple).content.textContent.includes('EDIT-3'));
  });

  await check('a change by another program is picked up', async () => {
    await wait(2200); // past the window that ignores our own save
    copyFileSync(file('macros.docm').fsPath, simple.fsPath);
    await until('reload', () => doc(simple).content.textContent.includes('macros'));
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
  });

  await check('backup holds the unsaved work', async () => {
    const u = file('sample.docx');
    await open(u);
    await type(u, 'BACKUP ');
    const dest = file('backup/copy');
    const cancel = new vscode.CancellationTokenSource();
    const backup = await provider.backupCustomDocument(doc(u), { destination: dest });
    assert.ok((await onDisk(dest)).includes('BACKUP'));
    const restored = await provider.openCustomDocument(u, { backupId: backup.id, openContext: undefined } as never, );
    assert.ok(restored.dirty && restored.content.textContent.includes('BACKUP'));
    cancel.dispose();
    await vscode.commands.executeCommand('workbench.action.files.revert');
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
  });

  await check('an empty file becomes a new document', async () => {
    const u = file('empty.docx');
    await open(u);
    await type(u, 'Brand new');
    await vscode.commands.executeCommand('workbench.action.files.save');
    await until('saved', () => !tab()!.isDirty);
    assert.strictEqual(await onDisk(u), 'Brand new');
  });

  await check('a restricted document stays read-only', async () => {
    const u = file('protected.docx');
    await open(u);
    provider.command('type', 'NOPE');
    await wait(400);
    assert.ok(!doc(u).content.textContent.includes('NOPE') && !tab()!.isDirty);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
  });
}
