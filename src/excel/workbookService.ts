import * as XLSX from 'xlsx';
import type { LambdaFunction } from '../models';
import { FormulaParserService } from '../parser';
import { WorkbookBackupService } from '../services/workbookBackupService';

interface DefinedNameRecord {
  readonly Name: string;
  readonly Ref: string;
  readonly Sheet?: number;
  readonly Comment?: string;
  readonly Description?: string;
}

interface MutableDefinedNameRecord {
  Name: string;
  Ref: string;
  Sheet?: number;
  Comment?: string;
  Description?: string;
}

export interface ScopeValidationResult {
  readonly isValid: boolean;
  readonly reason?: string;
}

function resolveDefinedNameScope(entry: DefinedNameRecord, sheetNames: readonly string[]): string {
  if (entry.Sheet === undefined) {
    return 'Workbook';
  }

  const sheetName = sheetNames[entry.Sheet];
  return sheetName ? `Worksheet:${sheetName}` : `Worksheet:#${entry.Sheet}`;
}

function resolveSheetIndexFromScope(scope: string, sheetNames: readonly string[]): number | undefined {
  if (scope === 'Workbook') {
    return undefined;
  }

  if (!scope.startsWith('Worksheet:')) {
    return undefined;
  }

  const sheetName = scope.slice('Worksheet:'.length).trim();
  const sheetIndex = sheetNames.findIndex((name) => name === sheetName);

  if (sheetIndex >= 0) {
    return sheetIndex;
  }

  return undefined;
}

function validateScope(scope: string, sheetNames: readonly string[]): ScopeValidationResult {
  if (scope === 'Workbook') {
    return { isValid: true };
  }

  if (!scope.startsWith('Worksheet:')) {
    return {
      isValid: false,
      reason: `Unsupported scope format: ${scope}. Expected Workbook or Worksheet:<SheetName>.`
    };
  }

  const sheetIndex = resolveSheetIndexFromScope(scope, sheetNames);
  if (sheetIndex === undefined) {
    const sheetName = scope.slice('Worksheet:'.length).trim();
    return {
      isValid: false,
      reason: `Worksheet scope not found in workbook: ${sheetName}.`
    };
  }

  return { isValid: true };
}

function resolveBookType(workbookPath: string): 'xls' | 'xlsx' | 'xlsm' {
  const normalized = workbookPath.toLowerCase();
  if (normalized.endsWith('.xlsm')) {
    return 'xlsm';
  }

  if (normalized.endsWith('.xls')) {
    return 'xls';
  }

  return 'xlsx';
}

export class WorkbookService {
  private readonly parser = new FormulaParserService();

  constructor(private readonly backupService: WorkbookBackupService = new WorkbookBackupService()) {}

  public readDefinedNames(workbookPath: string): readonly LambdaFunction[] {
    const workbook = XLSX.readFile(workbookPath, {
      cellFormula: true,
      bookVBA: true,
      dense: true
    });

    const names = (workbook.Workbook?.Names ?? []) as readonly DefinedNameRecord[];
    const sheetNames = workbook.SheetNames ?? [];

    const mapped = names.map((entry) => {
      const parsed = this.parser.parse(entry.Name, entry.Ref);
      return {
        name: parsed.name,
        scope: resolveDefinedNameScope(entry, sheetNames),
        formula: parsed.formula,
        description: entry.Comment ?? entry.Description,
        sourceWorkbookPath: workbookPath,
        sourceDefinedNameRef: entry.Ref
      } satisfies LambdaFunction;
    });

    return mapped;
  }

  public readLambdaDefinedNames(workbookPath: string): readonly LambdaFunction[] {
    const all = this.readDefinedNames(workbookPath);
    return all.filter((item) => this.parser.parse(item.name, item.formula).isLambda);
  }

  public validateLambdaScope(workbookPath: string, scope: string): ScopeValidationResult {
    const workbook = XLSX.readFile(workbookPath, {
      cellFormula: true,
      bookVBA: true,
      dense: true
    });

    const sheetNames = workbook.SheetNames ?? [];
    return validateScope(scope, sheetNames);
  }

  public async upsertLambdaDefinedName(
    workbookPath: string,
    lambdaFunction: LambdaFunction
  ): Promise<{ backupPath: string; action: 'created' | 'updated' }> {
    const workbook = XLSX.readFile(workbookPath, {
      cellFormula: true,
      bookVBA: true,
      dense: true
    });

    workbook.Workbook ??= { Names: [] };
    workbook.Workbook.Names ??= [];
    const sheetNames = workbook.SheetNames ?? [];

    const names = workbook.Workbook.Names as MutableDefinedNameRecord[];
    const scopeValidation = validateScope(lambdaFunction.scope, sheetNames);
    if (!scopeValidation.isValid) {
      throw new Error(scopeValidation.reason ?? `Invalid scope: ${lambdaFunction.scope}.`);
    }

    const existingIndex = names.findIndex((entry) => {
      const entryScope = resolveDefinedNameScope(entry, sheetNames);
      return entry.Name === lambdaFunction.name && entryScope === lambdaFunction.scope;
    });
    const targetSheetIndex = resolveSheetIndexFromScope(lambdaFunction.scope, sheetNames);

    const action: 'created' | 'updated' = existingIndex >= 0 ? 'updated' : 'created';
    if (existingIndex >= 0) {
      const existing = names[existingIndex];
      names[existingIndex] = {
        Name: lambdaFunction.name,
        Ref: lambdaFunction.formula,
        Sheet: targetSheetIndex,
        Comment: lambdaFunction.description ?? existing?.Comment,
        Description: lambdaFunction.description ?? existing?.Description
      };
    } else {
      names.push({
        Name: lambdaFunction.name,
        Ref: lambdaFunction.formula,
        Sheet: targetSheetIndex,
        Comment: lambdaFunction.description,
        Description: lambdaFunction.description
      });
    }

    const backupPath = await this.backupService.createBackup(workbookPath);
    XLSX.writeFile(workbook, workbookPath, {
      bookType: resolveBookType(workbookPath)
    });

    return { backupPath, action };
  }
}
