import type { LambdaFunction } from './lambdaFunction';

export enum SyncActionType {
  CreateInWorkbook = 'CreateInWorkbook',
  UpdateInWorkbook = 'UpdateInWorkbook',
  DeleteFromWorkbook = 'DeleteFromWorkbook',
  CreateInFiles = 'CreateInFiles',
  UpdateInFiles = 'UpdateInFiles',
  DeleteFromFiles = 'DeleteFromFiles',
  Conflict = 'Conflict'
}

export interface SyncAction {
  readonly type: SyncActionType;
  readonly lambdaName: string;
  readonly filePath?: string;
  readonly workbookFormula?: string;
  readonly fileFormula?: string;
  readonly reason: string;
  readonly workbookVersion?: LambdaFunction;
  readonly fileVersion?: LambdaFunction;
}
