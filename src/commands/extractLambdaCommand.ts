import * as vscode from 'vscode';
import { WorkbookService } from '../excel/workbookService';
import { FormulaLocalizationService, LambdaExtractor, LambdaWriter } from '../services';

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
    openLabel: 'Select workbook to extract LAMBDAs'
  });

  return selected?.[0];
}

export function createExtractLambdaCommand(
  output: vscode.OutputChannel,
  extensionPath: string
): (uri?: vscode.Uri) => Promise<void> {
  const workbookService = new WorkbookService();
  const extractor = new LambdaExtractor(workbookService);
  const localizationService = new FormulaLocalizationService(extensionPath, output);

  return async (uri?: vscode.Uri): Promise<void> => {
    const workbookUri = await resolveWorkbookUri(uri);

    if (!workbookUri) {
      return;
    }

    try {
      const localizationConfig = vscode.workspace.getConfiguration('excelLambda.localization');
      const locale = localizationConfig.get<string>('locale', 'pt-BR');
      const customMapFilePath = localizationConfig.get<string>('customMapFilePath', '');
      const workspacePath = vscode.workspace.workspaceFolders?.[0]?.uri.fsPath;

      const localizationSettings = workspacePath
        ? { locale, customMapFilePath, workspacePath }
        : { locale, customMapFilePath };

      const localizeFormulaPreview = await localizationService.createLocalizer(localizationSettings);
      const writer = new LambdaWriter(localizeFormulaPreview);

      const lambdas = extractor.extract(workbookUri.fsPath);
      const written = await writer.writeMany(workbookUri.fsPath, lambdas);

      output.appendLine(`Extracted ${written.length} LAMBDA functions from ${workbookUri.fsPath}.`);
      for (const item of written) {
        output.appendLine(`- ${item.lambdaName} -> ${item.targetPath}`);
      }

      output.show(true);
      void vscode.window.showInformationMessage(
        `Extracted ${written.length} LAMBDA functions to the lambdas folder.`
      );
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Unknown extraction error.';
      output.appendLine(`Extraction failed: ${message}`);
      output.show(true);
      void vscode.window.showErrorMessage(`Excel Lambda Tools: ${message}`);
    }
  };
}
