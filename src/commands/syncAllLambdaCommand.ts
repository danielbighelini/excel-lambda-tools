import * as vscode from 'vscode';
import { access } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { WorkbookService } from '../excel/workbookService';
import type { LambdaFunction } from '../models';
import { LambdaFileRepository } from '../services';
import { getWorkbookIdentityFolderName } from '../utils/workbookIdentity';

function isWorkbookPath(path: string): boolean {
  const lower = path.toLowerCase();
  return lower.endsWith('.xls') || lower.endsWith('.xlsx') || lower.endsWith('.xlsm');
}

async function resolveWorkbookUri(uri?: vscode.Uri): Promise<vscode.Uri | undefined> {
  if (uri && isWorkbookPath(uri.fsPath)) {
    return uri;
  }

  const selected = await vscode.window.showOpenDialog({
    canSelectMany: false,
    canSelectFiles: true,
    canSelectFolders: false,
    filters: {
      'Excel Workbook': ['xls', 'xlsx', 'xlsm']
    },
    openLabel: 'Select workbook to sync all LAMBDAs'
  });

  return selected?.[0];
}

export function createSyncAllLambdaCommand(
  output: vscode.OutputChannel
): (uri?: vscode.Uri) => Promise<void> {
  const workbookService = new WorkbookService();
  const lambdaFileRepository = new LambdaFileRepository();

  return async (uri?: vscode.Uri): Promise<void> => {
    const workbookUri = await resolveWorkbookUri(uri);

    if (!workbookUri) {
      return;
    }

    const lambdasDir = join(
      dirname(workbookUri.fsPath),
      'lambdas',
      getWorkbookIdentityFolderName(workbookUri.fsPath)
    );

    try {
      await access(lambdasDir);
    } catch {
      void vscode.window.showWarningMessage(
        'No lambdas folder found for this workbook. Run Extract first for this workbook.'
      );
      return;
    }

    try {
      const lambdaFunctions = await lambdaFileRepository.list(workbookUri.fsPath, lambdasDir);

      if (lambdaFunctions.length === 0) {
        void vscode.window.showWarningMessage('No .lambda files found to sync.');
        return;
      }

      let created = 0;
      let updated = 0;
      let skippedByScope = 0;
      const lambdasToSync: LambdaFunction[] = [];

      for (const lambdaFunction of lambdaFunctions) {
        const scopeValidation = workbookService.validateLambdaScope(
          workbookUri.fsPath,
          lambdaFunction.scope
        );

        if (!scopeValidation.isValid) {
          skippedByScope += 1;
          output.appendLine(
            `Skipped ${lambdaFunction.name} (${lambdaFunction.scope}): ${scopeValidation.reason}`
          );
          continue;
        }

        lambdasToSync.push(lambdaFunction);
      }

      if (lambdasToSync.length === 0) {
        output.show(true);
        void vscode.window.showWarningMessage(
          `No LAMBDA functions were synced. Skipped by scope: ${skippedByScope}.`
        );
        return;
      }

      const backupPath = await workbookService.createBackup(workbookUri.fsPath);
      output.appendLine(`Backup created: ${backupPath}`);

      const results = await workbookService.upsertLambdaDefinedNames(
        workbookUri.fsPath,
        lambdasToSync
      );

      for (const result of results) {
        if (result.action === 'created') {
          created += 1;
        } else {
          updated += 1;
        }

        output.appendLine(
          `Synced ${result.lambdaName} (${result.action}) -> ${workbookUri.fsPath}`
        );
      }

      output.show(true);
      void vscode.window.showInformationMessage(
        `Sync completed. Created: ${created}, Updated: ${updated}, Skipped by scope: ${skippedByScope}, Total: ${lambdaFunctions.length}.`
      );
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unknown sync-all error.';
      output.appendLine(`Sync ALL failed: ${message}`);
      output.show(true);
      void vscode.window.showErrorMessage(`Excel Lambda Tools: ${message}`);
    }
  };
}
