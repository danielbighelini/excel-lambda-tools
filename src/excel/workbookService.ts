import * as XLSX from 'xlsx';
import type { LambdaFunction } from '../models';
import { FormulaParserService } from '../parser';
import { WorkbookBackupService } from '../services/workbookBackupService';
import { WorkbookXmlEditor } from './workbookXmlEditor';
import type { DefinedNameUpsertInput } from './workbookXmlEditor';

interface DefinedNameRecord {
  readonly Name: string;
  readonly Ref: string;
  readonly Sheet?: number;
  readonly Comment?: string;
  readonly Description?: string;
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

function toDefinedNameUpsertInput(lambdaFunction: LambdaFunction): DefinedNameUpsertInput {
  return {
    name: lambdaFunction.name,
    formula: lambdaFunction.formula,
    scope: lambdaFunction.scope,
    ...(lambdaFunction.description !== undefined
      ? { description: lambdaFunction.description }
      : {}),
    ...(lambdaFunction.rawFormulaSnapshot !== undefined
      ? { rawFormulaSnapshot: lambdaFunction.rawFormulaSnapshot }
      : {})
  };
}

export class WorkbookService {
  private readonly parser = new FormulaParserService();
  private readonly xmlEditor = new WorkbookXmlEditor();

  constructor(private readonly backupService: WorkbookBackupService = new WorkbookBackupService()) {}

  public async createBackup(workbookPath: string): Promise<string> {
    return this.backupService.createBackup(workbookPath);
  }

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
      const description = entry.Comment ?? entry.Description;
      return {
        name: parsed.name,
        scope: resolveDefinedNameScope(entry, sheetNames),
        formula: parsed.formula,
        ...(description !== undefined ? { description } : {}),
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
  ): Promise<{ action: 'created' | 'updated' }> {
    const action = await this.xmlEditor.upsertDefinedName(
      workbookPath,
      toDefinedNameUpsertInput(lambdaFunction)
    );
    return { action };
  }

  public async upsertLambdaDefinedNames(
    workbookPath: string,
    lambdaFunctions: readonly LambdaFunction[]
  ): Promise<readonly { readonly lambdaName: string; readonly action: 'created' | 'updated' }[]> {
    return this.xmlEditor.upsertDefinedNames(
      workbookPath,
      lambdaFunctions.map((lambdaFunction) => toDefinedNameUpsertInput(lambdaFunction))
    );
  }
}
