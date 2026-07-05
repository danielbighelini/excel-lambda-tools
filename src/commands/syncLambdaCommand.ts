import * as vscode from 'vscode';
import { readdir } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import { WorkbookService } from '../excel/workbookService';
import { LambdaFileRepository } from '../services';
import { getWorkbookIdentityFolderName, isWorkbookIdentityFolder } from '../utils/workbookIdentity';

function isLambdaFilePath(path: string): boolean {
  return path.toLowerCase().endsWith('.lambda');
}

function isWorkbookPath(path: string): path is string {
  const lower = path.toLowerCase();
  return lower.endsWith('.xls') || lower.endsWith('.xlsx') || lower.endsWith('.xlsm');
}

async function resolveLambdaUri(uri?: vscode.Uri): Promise<vscode.Uri | undefined> {
  if (uri && isLambdaFilePath(uri.fsPath)) {
    return uri;
  }

  const selected = await vscode.window.showOpenDialog({
    canSelectMany: false,
    canSelectFiles: true,
    canSelectFolders: false,
    filters: {
      'LAMBDA Function': ['lambda']
    },
    openLabel: 'Select LAMBDA function to sync'
  });

  return selected?.[0];
}

async function resolveWorkbookFromLambda(lambdaUri: vscode.Uri): Promise<vscode.Uri | undefined> {
  const lambdaDir = dirname(lambdaUri.fsPath);
  const parentDir = dirname(lambdaDir);
  const isInsideWorkbookScopedFolder = basename(parentDir).toLowerCase() === 'lambdas';
  const workbookSearchDir = isInsideWorkbookScopedFolder ? dirname(parentDir) : lambdaDir;

  const entries = await readdir(workbookSearchDir, { withFileTypes: true });
  let candidates = entries
    .filter((entry) => entry.isFile() && isWorkbookPath(entry.name) && !entry.name.startsWith('~$'))
    .map((entry) => vscode.Uri.file(join(workbookSearchDir, entry.name)));

  if (isInsideWorkbookScopedFolder) {
    const identityFolder = basename(lambdaDir);
    const narrowed = candidates.filter((candidate) =>
      isWorkbookIdentityFolder(identityFolder, candidate.fsPath)
    );

    if (narrowed.length > 0) {
      candidates = narrowed;
    }
  }

  if (candidates.length === 1) {
    return candidates[0];
  }

  if (candidates.length > 1) {
    const picked = await vscode.window.showQuickPick(
      candidates.map((candidate) => ({ label: basename(candidate.fsPath), uri: candidate })),
      {
        placeHolder: 'Select workbook to sync this LAMBDA function with'
      }
    );

    return picked?.uri;
  }

  const selected = await vscode.window.showOpenDialog({
    canSelectMany: false,
    canSelectFiles: true,
    canSelectFolders: false,
    filters: {
      'Excel Workbook': ['xls', 'xlsx', 'xlsm']
    },
    openLabel: 'Select workbook to sync'
  });

  return selected?.[0];
}

export function createSyncLambdaCommand(output: vscode.OutputChannel): (uri?: vscode.Uri) => Promise<void> {
  const workbookService = new WorkbookService();
  const lambdaFileRepository = new LambdaFileRepository();

  return async (uri?: vscode.Uri): Promise<void> => {
    const lambdaUri = await resolveLambdaUri(uri);

    if (!lambdaUri) {
      return;
    }

    const workbookUri = await resolveWorkbookFromLambda(lambdaUri);

    if (!workbookUri) {
      return;
    }

    try {
      const lambdaReadResult = await lambdaFileRepository.readOne(lambdaUri.fsPath, workbookUri.fsPath);
      const lambdaFunction = lambdaReadResult.lambdaFunction;
      const targetWorkbookName = basename(workbookUri.fsPath);
      const targetWorkbookFolder = getWorkbookIdentityFolderName(workbookUri.fsPath);

      if (
        (lambdaReadResult.sourceWorkbookName &&
          lambdaReadResult.sourceWorkbookName !== targetWorkbookName) ||
        (lambdaReadResult.sourceWorkbookFolder &&
          lambdaReadResult.sourceWorkbookFolder !== targetWorkbookFolder)
      ) {
        const force = await vscode.window.showWarningMessage(
          `This .lambda file was extracted from ${lambdaReadResult.sourceWorkbookName ?? 'another workbook'}. Continue syncing to ${targetWorkbookName}?`,
          { modal: true },
          'Continue'
        );

        if (force !== 'Continue') {
          return;
        }
      }

      const confirm = await vscode.window.showInformationMessage(
        `Sync ${lambdaFunction.name} with workbook ${targetWorkbookName}?`,
        { modal: true },
        'Sync'
      );

      if (confirm !== 'Sync') {
        return;
      }

      const scopeValidation = workbookService.validateLambdaScope(
        workbookUri.fsPath,
        lambdaFunction.scope
      );
      if (!scopeValidation.isValid) {
        output.appendLine(
          `Sync blocked for ${lambdaFunction.name} (${lambdaFunction.scope}): ${scopeValidation.reason}`
        );
        output.show(true);
        void vscode.window.showErrorMessage(
          `Excel Lambda Tools: ${scopeValidation.reason ?? 'Invalid scope for selected workbook.'}`
        );
        return;
      }

      const syncResult = await workbookService.upsertLambdaDefinedName(
        workbookUri.fsPath,
        lambdaFunction
      );

      const backupPath = await workbookService.createBackup(workbookUri.fsPath);

      output.appendLine(
        `Synced ${lambdaFunction.name} (${syncResult.action}) -> ${workbookUri.fsPath}`
      );
      output.appendLine(`Backup created: ${backupPath}`);
      output.show(true);

      void vscode.window.showInformationMessage(
        `LAMBDA synced (${syncResult.action}). Backup saved at: ${backupPath}`
      );
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unknown sync error.';
      output.appendLine(`Sync failed: ${message}`);
      output.show(true);
      void vscode.window.showErrorMessage(`Excel Lambda Tools: ${message}`);
    }
  };
}
