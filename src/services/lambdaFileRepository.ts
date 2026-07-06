import { basename } from 'node:path';
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import type { LambdaFunction } from '../models';

const RAW_FORMULA_HEADER = 'Raw Formula Snapshot (en-US) - Preview Only:';

interface ParsedLambdaFile {
  readonly name: string;
  readonly scope: string;
  readonly description?: string;
  readonly formula: string;
  readonly rawFormulaSnapshot?: string;
  readonly sourceWorkbookName?: string;
  readonly sourceWorkbookFolder?: string;
}

export interface ReadLambdaFileResult {
  readonly lambdaFunction: LambdaFunction;
  readonly sourceWorkbookName?: string;
  readonly sourceWorkbookFolder?: string;
}

function parseLambdaFile(content: string): ParsedLambdaFile {
  const lines = content.split(/\r?\n/);
  const nameLine = lines.find((line) => line.startsWith('Name: '));

  if (!nameLine) {
    throw new Error('Invalid .lambda file. Expected header "Name: <lambdaName>".');
  }

  const name = nameLine.replace('Name: ', '').trim();
  const scopeLine = lines.find((line) => line.startsWith('Scope: '));
  const descriptionLine = lines.find((line) => line.startsWith('Description: '));
  const sourceWorkbookLine = lines.find((line) => line.startsWith('Source Workbook: '));
  const sourceWorkbookFolderLine = lines.find((line) => line.startsWith('Source Workbook Folder: '));

  let formula = '';
  const formulaHeaderIndex = lines.findIndex((line) => line.trim() === 'Formula:');

  if (formulaHeaderIndex >= 0) {
    const formulaLines: string[] = [];
    for (let index = formulaHeaderIndex + 1; index < lines.length; index += 1) {
      const currentLine = lines[index]?.trim() ?? '';

      if (
        currentLine === 'Localized Formula (pt-BR) - Preview Only:' ||
        currentLine === RAW_FORMULA_HEADER ||
        currentLine === 'Name:'
      ) {
        break;
      }

      if (formulaLines.length === 0 && currentLine.length === 0) {
        continue;
      }

      if (formulaLines.length > 0 && currentLine.length === 0) {
        break;
      }

      formulaLines.push(lines[index] ?? '');
    }

    formula = formulaLines.join('\n').trim();
  } else {
    const formulaStart = lines.findIndex((line) => line.trim().startsWith('='));
    if (formulaStart >= 0) {
      formula = lines.slice(formulaStart).join('\n').trim();
    }
  }

  if (!formula.startsWith('=')) {
    throw new Error(`Invalid .lambda file for ${name}. Formula section must start with '='.`);
  }

  let rawFormulaSnapshot: string | undefined;
  const rawHeaderIndex = lines.findIndex((line) => line.trim() === RAW_FORMULA_HEADER);
  if (rawHeaderIndex >= 0) {
    const rawLines: string[] = [];
    for (let index = rawHeaderIndex + 1; index < lines.length; index += 1) {
      const currentLine = lines[index]?.trim() ?? '';
      if (rawLines.length === 0 && currentLine.length === 0) {
        continue;
      }
      if (rawLines.length > 0 && currentLine.length === 0) {
        break;
      }
      rawLines.push(lines[index] ?? '');
    }
    rawFormulaSnapshot = rawLines.join('\n').trim() || undefined;
  }

  const description = descriptionLine?.replace('Description: ', '').trim();
  const sourceWorkbookName = sourceWorkbookLine?.replace('Source Workbook: ', '').trim();
  const sourceWorkbookFolder = sourceWorkbookFolderLine
    ?.replace('Source Workbook Folder: ', '')
    .trim();

  return {
    name,
    scope: scopeLine?.replace('Scope: ', '').trim() ?? 'Workbook',
    formula,
    ...(description !== undefined ? { description } : {}),
    ...(rawFormulaSnapshot !== undefined ? { rawFormulaSnapshot } : {}),
    ...(sourceWorkbookName !== undefined ? { sourceWorkbookName } : {}),
    ...(sourceWorkbookFolder !== undefined ? { sourceWorkbookFolder } : {})
  };
}

export class LambdaFileRepository {
  public async readOne(filePath: string, workbookPath: string): Promise<ReadLambdaFileResult> {
    const content = await readFile(filePath, { encoding: 'utf8' });
    const parsed = parseLambdaFile(content);

    const lambdaFunction: LambdaFunction = {
      name: parsed.name,
      scope: parsed.scope,
      formula: parsed.formula,
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: basename(filePath),
      ...(parsed.description !== undefined ? { description: parsed.description } : {}),
      ...(parsed.rawFormulaSnapshot !== undefined ? { rawFormulaSnapshot: parsed.rawFormulaSnapshot } : {})
    };

    return {
      lambdaFunction,
      ...(parsed.sourceWorkbookName !== undefined
        ? { sourceWorkbookName: parsed.sourceWorkbookName }
        : {}),
      ...(parsed.sourceWorkbookFolder !== undefined
        ? { sourceWorkbookFolder: parsed.sourceWorkbookFolder }
        : {})
    };
  }

  public async list(workbookPath: string, lambdasDir: string): Promise<readonly LambdaFunction[]> {
    const entries = await readdir(lambdasDir, { withFileTypes: true });
    const lambdaFiles = entries
      .filter((entry) => entry.isFile() && entry.name.toLowerCase().endsWith('.lambda'))
      .map((entry) => entry.name);

    const lambdas: LambdaFunction[] = [];

    for (const file of lambdaFiles) {
      const filePath = join(lambdasDir, file);
      const content = await readFile(filePath, { encoding: 'utf8' });
      const parsed = parseLambdaFile(content);

      lambdas.push({
        name: parsed.name,
        scope: parsed.scope,
        formula: parsed.formula,
        sourceWorkbookPath: workbookPath,
        sourceDefinedNameRef: parsed.formula,
        ...(parsed.description !== undefined ? { description: parsed.description } : {}),
        ...(parsed.rawFormulaSnapshot !== undefined ? { rawFormulaSnapshot: parsed.rawFormulaSnapshot } : {})
      });
    }

    return lambdas;
  }
}
