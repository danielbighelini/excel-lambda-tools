import * as vscode from 'vscode';
import {
  createExtractLambdaCommand,
  createSyncAllLambdaCommand,
  createSyncLambdaCommand
} from './commands';

export function activate(context: vscode.ExtensionContext): void {
  const output = vscode.window.createOutputChannel('Excel Lambda Tools');

  const extractDisposable = vscode.commands.registerCommand(
    'excelLambda.extract',
    createExtractLambdaCommand(output, context.extensionPath)
  );

  const syncDisposable = vscode.commands.registerCommand(
    'excelLambda.sync',
    createSyncLambdaCommand(output)
  );

  const syncAllDisposable = vscode.commands.registerCommand(
    'excelLambda.syncAll',
    createSyncAllLambdaCommand(output)
  );

  context.subscriptions.push(output, extractDisposable, syncDisposable, syncAllDisposable);
}

export function deactivate(): void {
  // No-op by design. Subscriptions are disposed by VS Code.
}
