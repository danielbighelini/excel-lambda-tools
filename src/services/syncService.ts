import type { LambdaFunction, SyncAction, SyncResult } from '../models';
import { SyncActionType } from '../models';
import { DependencyAnalyzer } from './dependencyAnalyzer';

export interface SyncServiceOptions {
  readonly dryRun: boolean;
}

export interface SyncInput {
  readonly workbookPath: string;
  readonly workbookLambdas: readonly LambdaFunction[];
  readonly fileLambdas: readonly LambdaFunction[];
}

export class SyncService {
  constructor(private readonly dependencyAnalyzer: DependencyAnalyzer) {}

  public previewSync(input: SyncInput, options: SyncServiceOptions): SyncResult {
    const actions: SyncAction[] = [];
    const workbookByName = new Map(input.workbookLambdas.map((lambda) => [lambda.name, lambda]));
    const fileByName = new Map(input.fileLambdas.map((lambda) => [lambda.name, lambda]));

    for (const [name, workbookLambda] of workbookByName.entries()) {
      const fileLambda = fileByName.get(name);
      if (!fileLambda) {
        actions.push({
          type: SyncActionType.CreateInFiles,
          lambdaName: name,
          workbookFormula: workbookLambda.formula,
          reason: 'Function exists in workbook but is missing in lambda files.',
          workbookVersion: workbookLambda
        });
        continue;
      }

      if (workbookLambda.formula !== fileLambda.formula) {
        actions.push({
          type: SyncActionType.Conflict,
          lambdaName: name,
          workbookFormula: workbookLambda.formula,
          fileFormula: fileLambda.formula,
          reason: 'Workbook and file definitions diverge and require conflict resolution.',
          workbookVersion: workbookLambda,
          fileVersion: fileLambda
        });
      }
    }

    for (const [name, fileLambda] of fileByName.entries()) {
      if (!workbookByName.has(name)) {
        actions.push({
          type: SyncActionType.CreateInWorkbook,
          lambdaName: name,
          fileFormula: fileLambda.formula,
          reason: 'Function exists in lambda files but is missing in workbook.',
          fileVersion: fileLambda
        });
      }
    }

    this.dependencyAnalyzer.buildGraph([...input.workbookLambdas, ...input.fileLambdas]);

    const summary = {
      creates: actions.filter((action) =>
        [SyncActionType.CreateInFiles, SyncActionType.CreateInWorkbook].includes(action.type)
      ).length,
      updates: actions.filter((action) =>
        [SyncActionType.UpdateInFiles, SyncActionType.UpdateInWorkbook].includes(action.type)
      ).length,
      deletes: actions.filter((action) =>
        [SyncActionType.DeleteFromFiles, SyncActionType.DeleteFromWorkbook].includes(action.type)
      ).length,
      conflicts: actions.filter((action) => action.type === SyncActionType.Conflict).length
    };

    return {
      workbookPath: input.workbookPath,
      dryRun: options.dryRun,
      actions,
      summary
    };
  }
}
