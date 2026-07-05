import { mkdir, writeFile } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';
import type { LambdaFunction } from '../models';
import { sanitizeLambdaFileName } from '../utils/fileName';
import { normalizeExcelInternalPrefixes } from '../utils/formulaNormalization';
import { getWorkbookIdentityFolderName } from '../utils/workbookIdentity';

export interface LambdaWriteResult {
  readonly lambdaName: string;
  readonly targetPath: string;
}

export class LambdaWriter {
  constructor(
    private readonly localizeFormulaPreview: (canonicalFormula: string) => string =
      (canonicalFormula: string) => canonicalFormula
  ) {}

  public async writeMany(
    workbookPath: string,
    lambdas: readonly LambdaFunction[]
  ): Promise<readonly LambdaWriteResult[]> {
    const workbookFolder = getWorkbookIdentityFolderName(workbookPath);
    const targetDir = join(dirname(workbookPath), 'lambdas', workbookFolder);
    await mkdir(targetDir, { recursive: true });

    const outputs: LambdaWriteResult[] = [];

    for (const lambda of lambdas) {
      const safeName = sanitizeLambdaFileName(lambda.name);
      const targetPath = join(targetDir, `${safeName}.lambda`);
      const cleanFormula = normalizeExcelInternalPrefixes(lambda.formula);
      const localizedPreviewFormula = this.localizeFormulaPreview(cleanFormula);
      const descriptionLine = lambda.description?.trim().length
        ? [`Description: ${lambda.description.trim()}`, '']
        : [];
      const content = [
        `Name: ${lambda.name}`,
        `Scope: ${lambda.scope}`,
        `Source Workbook: ${basename(workbookPath)}`,
        `Source Workbook Folder: ${workbookFolder}`,
        ...descriptionLine,
        '',
        'Formula:',
        cleanFormula,
        '',
        'Localized Formula (pt-BR) - Preview Only:',
        localizedPreviewFormula,
        '',
        'Raw Formula Snapshot (en-US) - Preview Only:',
        lambda.formula,
        ''
      ].join('\n');
      await writeFile(targetPath, content, { encoding: 'utf8' });
      outputs.push({ lambdaName: lambda.name, targetPath });
    }

    return outputs;
  }
}
