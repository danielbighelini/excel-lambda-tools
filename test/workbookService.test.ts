import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { WorkbookService } from '../src/excel/workbookService';

const tempFolders: string[] = [];

afterEach(async () => {
  await Promise.all(tempFolders.map((folder) => rm(folder, { recursive: true, force: true })));
  tempFolders.length = 0;
});

function sortedKeys(entries: Record<string, Uint8Array>): string[] {
  return Object.keys(entries).sort((left, right) => left.localeCompare(right));
}

function readUInt16(buffer: Buffer, offset: number): number {
  return buffer.readUInt16LE(offset);
}

function readUInt32(buffer: Buffer, offset: number): number {
  return buffer.readUInt32LE(offset);
}

function findEndOfCentralDirectoryOffset(buffer: Buffer): number {
  for (let offset = buffer.length - 22; offset >= 0; offset -= 1) {
    if (readUInt32(buffer, offset) === 0x06054b50) {
      return offset;
    }
  }

  throw new Error('EOCD not found.');
}

function getRawLocalEntrySegment(buffer: Buffer, entryName: string): Buffer {
  const eocdOffset = findEndOfCentralDirectoryOffset(buffer);
  const entryCount = readUInt16(buffer, eocdOffset + 10);
  const centralDirectoryOffset = readUInt32(buffer, eocdOffset + 16);
  const localOffsets: { name: string; offset: number }[] = [];
  let centralDirectoryCursor = centralDirectoryOffset;

  for (let index = 0; index < entryCount; index += 1) {
    const nameLength = readUInt16(buffer, centralDirectoryCursor + 28);
    const extraLength = readUInt16(buffer, centralDirectoryCursor + 30);
    const commentLength = readUInt16(buffer, centralDirectoryCursor + 32);
    const localHeaderOffset = readUInt32(buffer, centralDirectoryCursor + 42);
    const name = buffer
      .subarray(centralDirectoryCursor + 46, centralDirectoryCursor + 46 + nameLength)
      .toString('utf8');

    localOffsets.push({ name, offset: localHeaderOffset });
    centralDirectoryCursor += 46 + nameLength + extraLength + commentLength;
  }

  const sorted = localOffsets.sort((left, right) => left.offset - right.offset);
  const targetIndex = sorted.findIndex((entry) => entry.name === entryName);
  if (targetIndex < 0) {
    throw new Error(`Entry not found: ${entryName}`);
  }

  const start = sorted[targetIndex].offset;
  const end = sorted[targetIndex + 1]?.offset ?? centralDirectoryOffset;
  return Buffer.from(buffer.subarray(start, end));
}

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

  it('syncs one LAMBDA by replacing only xl/workbook.xml content in the zipped workbook', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');

    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    const setupEntries = unzipSync(new Uint8Array(await readFile(workbookPath)));
    setupEntries['xl/webextensions/taskpanes.xml'] = strToU8('<taskpanes>preserve me</taskpanes>');
    setupEntries['customXml/item1.xml'] = strToU8('<customXml>preserve me too</customXml>');
    await writeFile(workbookPath, Buffer.from(zipSync(setupEntries, { level: 6 })));

    const beforeZip = await readFile(workbookPath);
    const beforeEntries = unzipSync(new Uint8Array(beforeZip));
    const beforeCustomXmlSegment = getRawLocalEntrySegment(beforeZip, 'customXml/item1.xml');

    const service = new WorkbookService();
    const result = await service.upsertLambdaDefinedName(workbookPath, {
      name: 'FX.SIZE.LABEL',
      scope: 'Workbook',
      formula: '=LAMBDA(value, IF(value<10, "small", "large"))',
      description: 'Classifies a numeric value.',
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: 'FX.SIZE.LABEL.lambda'
    });

    expect(result.action).toBe('created');

    const afterZip = await readFile(workbookPath);
    const afterEntries = unzipSync(new Uint8Array(afterZip));
    const afterCustomXmlSegment = getRawLocalEntrySegment(afterZip, 'customXml/item1.xml');
    expect(sortedKeys(afterEntries)).toEqual(sortedKeys(beforeEntries));
    expect(Buffer.compare(afterCustomXmlSegment, beforeCustomXmlSegment)).toBe(0);

    for (const entry of Object.keys(beforeEntries)) {
      if (entry === 'xl/workbook.xml') {
        continue;
      }

      expect(Buffer.compare(Buffer.from(afterEntries[entry]), Buffer.from(beforeEntries[entry]))).toBe(
        0
      );
    }

    const workbookXml = strFromU8(afterEntries['xl/workbook.xml']);
    expect(workbookXml).toContain(
      '<definedName name="FX.SIZE.LABEL" comment="Classifies a numeric value.">_xlfn.LAMBDA'
    );
    expect(workbookXml).not.toContain('>=');
  });

  it('syncs multiple LAMBDAs in one workbook.xml update', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');

    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    workbook.Workbook = {
      Names: [{ Name: 'FX.UPDATE', Ref: '=LAMBDA(value, value)' }]
    };
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    const service = new WorkbookService();
    const results = await service.upsertLambdaDefinedNames(workbookPath, [
      {
        name: 'FX.UPDATE',
        scope: 'Workbook',
        formula: '=LAMBDA(value, value*2)',
        sourceWorkbookPath: workbookPath,
        sourceDefinedNameRef: 'FX.UPDATE.lambda'
      },
      {
        name: 'FX.CREATE',
        scope: 'Workbook',
        formula: '=LAMBDA(value, value+1)',
        sourceWorkbookPath: workbookPath,
        sourceDefinedNameRef: 'FX.CREATE.lambda'
      }
    ]);

    expect(results).toEqual([
      { lambdaName: 'FX.UPDATE', action: 'updated' },
      { lambdaName: 'FX.CREATE', action: 'created' }
    ]);

    const entries = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXml = strFromU8(entries['xl/workbook.xml']);
    expect(workbookXml).toContain('<definedName name="FX.UPDATE">_xlfn.LAMBDA(_xlpm.value, _xlpm.value*2)</definedName>');
    expect(workbookXml).toContain('<definedName name="FX.CREATE">_xlfn.LAMBDA(_xlpm.value, _xlpm.value+1)</definedName>');
  });

  it('inserts <definedNames> before <calcPr> in schema-compliant order when creating the first defined name', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    // Manually modify workbook.xml to insert a calcPr tag before sync
    const entriesBefore = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXmlBefore = strFromU8(entriesBefore['xl/workbook.xml']);
    const modifiedXmlBefore = workbookXmlBefore.replace(
      '</workbook>',
      '<calcPr calcId="193105"/></workbook>'
    );
    entriesBefore['xl/workbook.xml'] = strToU8(modifiedXmlBefore);
    await writeFile(workbookPath, Buffer.from(zipSync(entriesBefore, { level: 6 })));

    const service = new WorkbookService();
    const result = await service.upsertLambdaDefinedName(workbookPath, {
      name: 'FX.FIRST_LAMBDA',
      scope: 'Workbook',
      formula: '=LAMBDA(x, x+1)',
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: 'FX.FIRST_LAMBDA.lambda'
    });

    expect(result.action).toBe('created');

    const entries = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXml = strFromU8(entries['xl/workbook.xml']);
    expect(workbookXml).toContain('<definedNames>');
    expect(workbookXml).toContain('<calcPr');

    const definedNamesIndex = workbookXml.indexOf('<definedNames>');
    const calcPrIndex = workbookXml.indexOf('<calcPr');
    expect(definedNamesIndex).toBeGreaterThan(0);
    expect(calcPrIndex).toBeGreaterThan(0);
    expect(definedNamesIndex).toBeLessThan(calcPrIndex);
  });

  it('correctly handles formulas with absolute references ($) and text concatenation (&) without mangling', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    const service = new WorkbookService();
    await service.upsertLambdaDefinedName(workbookPath, {
      name: 'FX.MANGLE_TEST',
      scope: 'Workbook',
      formula: '=LAMBDA(val, val & $A$1)',
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: 'FX.MANGLE_TEST.lambda'
    });

    const entries = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXml = strFromU8(entries['xl/workbook.xml']);
    expect(workbookXml).toContain('<definedName name="FX.MANGLE_TEST">_xlfn.LAMBDA(_xlpm.val, _xlpm.val &amp; $A$1)</definedName>');
  });

  it('correctly finds and updates defined names written with single quotes or different attribute order', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    // Manually modify workbook.xml to contain a single-quoted defined name with localSheetId first
    const entriesBefore = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXmlBefore = strFromU8(entriesBefore['xl/workbook.xml']);
    const modifiedXmlBefore = workbookXmlBefore.replace(
      '</sheets>',
      '</sheets><definedNames><definedName localSheetId=\'0\' name=\'FX.QUOTE_TEST\'>LAMBDA(x, x)</definedName></definedNames>'
    );
    entriesBefore['xl/workbook.xml'] = strToU8(modifiedXmlBefore);
    const setupZip = zipSync(entriesBefore, { level: 6 });
    await writeFile(workbookPath, Buffer.from(setupZip));

    // Update it using the service
    const service = new WorkbookService();
    const result = await service.upsertLambdaDefinedName(workbookPath, {
      name: 'FX.QUOTE_TEST',
      scope: 'Worksheet:Sheet1',
      formula: '=LAMBDA(x, x+2)',
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: 'FX.QUOTE_TEST.lambda'
    });

    expect(result.action).toBe('updated');

    const entriesAfter = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXmlAfter = strFromU8(entriesAfter['xl/workbook.xml']);
    expect(workbookXmlAfter).toContain('_xlfn.LAMBDA(_xlpm.x, _xlpm.x+2)');
    // It should have replaced the old one, not duplicated it.
    const count = (workbookXmlAfter.match(/<definedName\b/g) ?? []).length;
    expect(count).toBe(1);
  });

  it('uses the rawFormulaSnapshot if the clean formula matches the clean version of the snapshot', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'excel-lambda-tools-'));
    tempFolders.push(folder);

    const workbookPath = join(folder, 'Workbook.xlsx');
    const workbook = XLSX.utils.book_new();
    const sheet = XLSX.utils.aoa_to_sheet([[1, 2, 3]]);
    XLSX.utils.book_append_sheet(workbook, sheet, 'Sheet1');
    XLSX.writeFile(workbook, workbookPath, { bookType: 'xlsx' });

    const service = new WorkbookService();
    await service.upsertLambdaDefinedName(workbookPath, {
      name: 'FX.SNAPSHOT_PRESERVE',
      scope: 'Workbook',
      formula: '=LAMBDA(x, x+1)',
      rawFormulaSnapshot: '=_xlfn.LAMBDA(_xlpm.x, _xlpm.x + 1)',
      sourceWorkbookPath: workbookPath,
      sourceDefinedNameRef: 'FX.SNAPSHOT_PRESERVE.lambda'
    });

    const entries = unzipSync(new Uint8Array(await readFile(workbookPath)));
    const workbookXml = strFromU8(entries['xl/workbook.xml']);
    expect(workbookXml).toContain('<definedName name="FX.SNAPSHOT_PRESERVE">_xlfn.LAMBDA(_xlpm.x, _xlpm.x + 1)</definedName>');
  });
});
