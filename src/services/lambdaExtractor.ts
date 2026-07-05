import type { LambdaFunction } from '../models';
import { WorkbookService } from '../excel/workbookService';

export class LambdaExtractor {
  constructor(private readonly workbookService: WorkbookService) {}

  public extract(workbookPath: string): readonly LambdaFunction[] {
    return this.workbookService.readLambdaDefinedNames(workbookPath);
  }
}
