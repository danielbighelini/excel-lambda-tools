import * as vscode from 'vscode';
import type { SyncResult } from '../models';

export class SyncPreviewView {
  constructor(private readonly output: vscode.OutputChannel) {}

  public render(result: SyncResult): void {
    this.output.appendLine('Excel Lambda Tools - Sync Preview');
    this.output.appendLine(`Workbook: ${result.workbookPath}`);
    this.output.appendLine(`Dry run: ${result.dryRun}`);
    this.output.appendLine(
      `Summary => creates: ${result.summary.creates}, updates: ${result.summary.updates}, deletes: ${result.summary.deletes}, conflicts: ${result.summary.conflicts}`
    );

    for (const action of result.actions) {
      this.output.appendLine(`- [${action.type}] ${action.lambdaName}: ${action.reason}`);
    }

    this.output.show(true);
  }
}
