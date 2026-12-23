// Launches VS Code with the extension and runs suite.ts inside it.
import { cpSync, existsSync, mkdirSync, mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { runTests } from '@vscode/test-electron';

async function main() {
  // Set when this is launched from a VS Code terminal; it would make Code start as plain Node.
  delete process.env.ELECTRON_RUN_AS_NODE;
  const root = join(__dirname, '..', '..', '..');
  const workspace = mkdtempSync(join(tmpdir(), 'word-reader-e2e-'));
  cpSync(join(root, 'test/fixtures'), workspace, { recursive: true });
  const userData = mkdtempSync(join(tmpdir(), 'wr-ud-'));
  mkdirSync(join(userData, 'User'), { recursive: true });
  // Auto Save on: documents must still wait for a manual save.
  writeFileSync(join(userData, 'User', 'settings.json'), JSON.stringify({ 'files.autoSave': 'afterDelay', 'files.autoSaveDelay': 200, 'workbench.startupEditor': 'none' }));
  const local = '/Applications/Visual Studio Code.app/Contents/MacOS/Code';
  await runTests({
    vscodeExecutablePath: process.env.VSCODE_PATH ?? (existsSync(local) ? local : undefined),
    extensionDevelopmentPath: root,
    extensionTestsPath: join(__dirname, 'suite.js'),
    launchArgs: [workspace, '--disable-extensions', '--user-data-dir', userData],
  });
}
main().catch((e) => {
  console.error(e);
  process.exit(1);
});
