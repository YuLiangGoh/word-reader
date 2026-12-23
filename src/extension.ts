import * as vscode from 'vscode';
import { WordEditorProvider } from './editor/WordEditorProvider';

export function activate(context: vscode.ExtensionContext) {
  const { provider, disposable } = WordEditorProvider.register(context);
  context.subscriptions.push(
    disposable,
    vscode.commands.registerCommand('wordReader.open', (uri?: vscode.Uri) => {
      const target = uri ?? activeUri();
      if (target) return vscode.commands.executeCommand('vscode.openWith', target, WordEditorProvider.viewType);
    }),
    vscode.commands.registerCommand('wordReader.save', () => vscode.commands.executeCommand('workbench.action.files.save')),
    ...['find', 'replace', 'outline', 'comments'].map((name) => vscode.commands.registerCommand(`wordReader.${name}`, () => provider.command(name))),
  );
  // For the end-to-end tests only.
  return context.extensionMode === vscode.ExtensionMode.Test ? { provider } : undefined;
}

function activeUri(): vscode.Uri | undefined {
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
  if (input instanceof vscode.TabInputText || input instanceof vscode.TabInputCustom) return input.uri;
  return undefined;
}

export function deactivate() {}
