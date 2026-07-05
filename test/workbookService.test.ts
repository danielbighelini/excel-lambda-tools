import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { afterEach, describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { WorkbookService } from '../src/excel/workbookService';

const tempFolders: string[] = [];

afterEach(async () => {
  await Promise.all(tempFolders.map((folder) => rm(folder, { recursive: true, force: true })));
  tempFolders.length = 0;
});

describe('WorkbookService', () => {
  it('reads only LAMBDA defined names', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsm');

    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');

    workbook.Workbook = {
      Names: [
        { Name: 'FX.NORMALIZE.TEXT', Ref: '=LAMBDA(text, TRIM(text))' },
        { Name: 'NOT_A_LAMBDA', Ref: '=SUM(Sheet1!A1:C1)' }
      ]
    };

    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsm' });

    const service = new WorkbookService();
    const lambdas = service.readLambdaDefinedNames(workbookPath);

    expect(lambdas).toHaveLength(1);
    expect(lambdas[0]?.name).toBe('FX.NORMALIZE.TEXT');
    expect(lambdas[0]?.formula).toContain('LAMBDA');
  });
});
