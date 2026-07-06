import { readFile, writeFile } from 'node:fs/promises';
import { deflateSync, unzipSync, strFromU8, strToU8 } from 'fflate';
import { normalizeExcelInternalPrefixes } from '../utils/formulaNormalization';

const WORKBOOK_XML_ENTRY = 'xl/workbook.xml';
const LOCAL_FILE_HEADER_SIGNATURE = 0x04034b50;
const CENTRAL_DIRECTORY_HEADER_SIGNATURE = 0x02014b50;
const END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06054b50;
const MAX_UINT32 = 0xffffffff;

export interface DefinedNameUpsertInput {
  readonly name: string;
  readonly formula: string;
  readonly scope: string;
  readonly description?: string;
  readonly rawFormulaSnapshot?: string;
}

export interface DefinedNameUpsertResult {
  readonly lambdaName: string;
  readonly action: 'created' | 'updated';
}

function xmlEscape(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function xmlUnescape(value: string): string {
  return value
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function regexEscape(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function parseSheetNames(workbookXml: string): string[] {
  const names: string[] = [];
  const sheetTagPattern = /<sheet\b[^>]*>/g;
  let match: RegExpExecArray | null;
  while ((match = sheetTagPattern.exec(workbookXml)) !== null) {
    const nameAttr = /\bname="([^"]*)"/.exec(match[0]);
    if (nameAttr) {
      names.push(xmlUnescape(nameAttr[1]));
    }
  }
  return names;
}

function resolveLocalSheetId(scope: string, sheetNames: readonly string[]): number | undefined {
  if (scope === 'Workbook') {
    return undefined;
  }
  if (scope.startsWith('Worksheet:')) {
    const sheetName = scope.slice('Worksheet:'.length).trim();
    const idx = sheetNames.indexOf(sheetName);
    return idx >= 0 ? idx : undefined;
  }
  return undefined;
}

interface Token {
  readonly type: 'string' | 'identifier' | 'number' | 'symbol' | 'whitespace';
  readonly value: string;
}

function tokenizeExcelFormula(formula: string): readonly Token[] {
  const tokens: Token[] = [];
  let i = 0;
  while (i < formula.length) {
    const char = formula[i];
    if (char === '"') {
      let str = '"';
      i++;
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            str += '""';
            i += 2;
          } else {
            str += '"';
            i++;
            break;
          }
        } else {
          str += formula[i];
          i++;
        }
      }
      tokens.push({ type: 'string', value: str });
    } else if (/[A-Za-z_]/.test(char)) {
      let id = '';
      while (i < formula.length && /[A-Za-z0-9_.]/.test(formula[i])) {
        id += formula[i];
        i++;
      }
      tokens.push({ type: 'identifier', value: id });
    } else if (/[0-9]/.test(char)) {
      let num = '';
      while (i < formula.length && /[0-9.]/.test(formula[i])) {
        num += formula[i];
        i++;
      }
      tokens.push({ type: 'number', value: num });
    } else if (/\s/.test(char)) {
      let ws = '';
      while (i < formula.length && /\s/.test(formula[i])) {
        ws += formula[i];
        i++;
      }
      tokens.push({ type: 'whitespace', value: ws });
    } else {
      tokens.push({ type: 'symbol', value: char });
      i++;
    }
  }
  return tokens;
}

interface ScopeState {
  readonly name: string;
  parenCount: number;
  argIndex: number;
  readonly args: Token[][];
}

function findDeclarations(tokens: readonly Token[]): ReadonlySet<string> {
  const stack: ScopeState[] = [];
  const declarations = new Set<string>();

  for (let idx = 0; idx < tokens.length; idx++) {
    const token = tokens[idx];
    const nextToken = tokens[idx + 1];

    if (token.type === 'identifier' && nextToken?.value === '(') {
      const name = token.value.toUpperCase();
      if (name === 'LAMBDA' || name === 'LET') {
        stack.push({
          name,
          parenCount: 0,
          argIndex: 0,
          args: [[]]
        });
        idx++; // skip '('
        continue;
      }
    }

    if (stack.length > 0) {
      const current = stack[stack.length - 1];
      if (token.value === '(') {
        current.parenCount++;
        current.args[current.argIndex].push(token);
      } else if (token.value === ')') {
        if (current.parenCount > 0) {
          current.parenCount--;
          current.args[current.argIndex].push(token);
        } else {
          // Scope complete
          if (current.name === 'LAMBDA') {
            for (let a = 0; a < current.args.length - 1; a++) {
              const argTokens = current.args[a];
              const filtered = argTokens.filter((t) => t.type !== 'whitespace');
              if (filtered.length === 1 && filtered[0].type === 'identifier') {
                declarations.add(filtered[0].value.toUpperCase());
              }
            }
          } else if (current.name === 'LET') {
            for (let a = 0; a < current.args.length - 1; a += 2) {
              const argTokens = current.args[a];
              const filtered = argTokens.filter((t) => t.type !== 'whitespace');
              if (filtered.length === 1 && filtered[0].type === 'identifier') {
                declarations.add(filtered[0].value.toUpperCase());
              }
            }
          }
          stack.pop();
        }
      } else if (token.value === ',' && current.parenCount === 0) {
        current.argIndex++;
        current.args.push([]);
      } else {
        current.args[current.argIndex].push(token);
      }
    }
  }

  return declarations;
}

const FUTURE_FUNCTIONS = new Set([
  'LAMBDA', 'LET', 'MAP', 'TOCOL', 'TEXTSPLIT', 'REGEXREPLACE', 'ISOMITTED',
  'SEQUENCE', 'SORTBY', 'FILTER', 'CHOOSECOLS', 'HSTACK', 'UNIQUE', 'TEXTJOIN',
  'XMATCH', 'BYROW', 'BYCOL', 'REDUCE', 'SCAN', 'MAKEARRAY', 'CHOOSEROWS',
  'VSTACK', 'TOROW', 'DROP', 'TAKE', 'EXPAND', 'REGEXP'
]);

export function compileExcelFormula(formula: string): string {
  const tokens = tokenizeExcelFormula(formula);
  const declarations = findDeclarations(tokens);

  let compiled = '';
  for (const token of tokens) {
    if (token.type === 'identifier') {
      const upperVal = token.value.toUpperCase();
      if (FUTURE_FUNCTIONS.has(upperVal)) {
        compiled += `_xlfn.${token.value}`;
      } else if (declarations.has(upperVal)) {
        compiled += `_xlpm.${token.value}`;
      } else {
        compiled += token.value;
      }
    } else {
      compiled += token.value;
    }
  }
  return compiled;
}

function toWorkbookXmlFormula(formula: string): string {
  return formula.startsWith('=') ? formula.slice(1) : formula;
}

function formulasEquivalent(f1: string, f2: string): boolean {
  const clean1 = normalizeExcelInternalPrefixes(f1);
  const clean2 = normalizeExcelInternalPrefixes(f2);
  const t1 = tokenizeExcelFormula(clean1).filter((t) => t.type !== 'whitespace');
  const t2 = tokenizeExcelFormula(clean2).filter((t) => t.type !== 'whitespace');

  if (t1.length !== t2.length) {
    return false;
  }

  for (let idx = 0; idx < t1.length; idx++) {
    if (
      t1[idx].type !== t2[idx].type ||
      t1[idx].value.toUpperCase() !== t2[idx].value.toUpperCase()
    ) {
      return false;
    }
  }

  return true;
}

function getPrefixedFormula(input: DefinedNameUpsertInput): string {
  if (input.rawFormulaSnapshot && formulasEquivalent(input.formula, input.rawFormulaSnapshot)) {
    return input.rawFormulaSnapshot;
  }
  return compileExcelFormula(input.formula);
}

function buildDefinedNameElement(input: DefinedNameUpsertInput, localSheetId: number | undefined): string {
  let attrs = `name="${xmlEscape(input.name)}"`;
  if (localSheetId !== undefined) {
    attrs += ` localSheetId="${localSheetId}"`;
  }
  if (input.description !== undefined) {
    attrs += ` comment="${xmlEscape(input.description)}"`;
  }
  const prefixed = getPrefixedFormula(input);
  return `<definedName ${attrs}>${xmlEscape(toWorkbookXmlFormula(prefixed))}</definedName>`;
}

function definedNamePattern(name: string, localSheetId: number | undefined): RegExp {
  const escapedName = regexEscape(xmlEscape(name));
  const localSheetIdMatcher =
    localSheetId === undefined
      ? '(?![^>]*\\blocalSheetId=)'
      : `(?=[^>]*\\blocalSheetId=["']${localSheetId}["'])`;

  return new RegExp(
    `<definedName\\b(?=[^>]*\\bname=["']${escapedName}["'])${localSheetIdMatcher}[^>]*(?:/>|>[\\s\\S]*?</definedName>)`
  );
}

function insertDefinedName(workbookXml: string, element: string): string {
  if (/<definedNames\s*\/>/.test(workbookXml)) {
    return workbookXml.replace(/<definedNames\s*\/>/, () => `<definedNames>${element}</definedNames>`);
  }

  if (/<definedNames[\s>]/.test(workbookXml)) {
    return workbookXml.replace('</definedNames>', () => `${element}</definedNames>`);
  }

  const insertTargets = ['</externalReferences>', '</functionGroups>', '</sheets>'];
  for (const target of insertTargets) {
    if (workbookXml.includes(target)) {
      return workbookXml.replace(target, () => `${target}<definedNames>${element}</definedNames>`);
    }
  }

  if (workbookXml.includes('</workbook>')) {
    return workbookXml.replace('</workbook>', () => `<definedNames>${element}</definedNames></workbook>`);
  }

  throw new Error('Invalid workbook.xml: missing closing </workbook> tag.');
}

function upsertDefinedNameInXml(
  workbookXml: string,
  input: DefinedNameUpsertInput,
  localSheetId: number | undefined
): { workbookXml: string; action: 'created' | 'updated' } {
  const element = buildDefinedNameElement(input, localSheetId);
  const existingPattern = definedNamePattern(input.name, localSheetId);

  if (existingPattern.test(workbookXml)) {
    return {
      workbookXml: workbookXml.replace(existingPattern, () => element),
      action: 'updated'
    };
  }

  return {
    workbookXml: insertDefinedName(workbookXml, element),
    action: 'created'
  };
}

interface EndOfCentralDirectory {
  readonly offset: number;
  readonly centralDirectoryOffset: number;
  readonly centralDirectorySize: number;
  readonly entryCount: number;
}

interface CentralDirectoryEntry {
  readonly name: string;
  readonly centralDirectoryOffset: number;
  readonly centralDirectoryLength: number;
  readonly localHeaderOffset: number;
  readonly compressionMethod: number;
  readonly generalPurposeBitFlag: number;
}

interface LocalEntrySegment {
  readonly entry: CentralDirectoryEntry;
  readonly start: number;
  readonly end: number;
}

function readUInt16(buffer: Buffer, offset: number): number {
  return buffer.readUInt16LE(offset);
}

function readUInt32(buffer: Buffer, offset: number): number {
  return buffer.readUInt32LE(offset);
}

function writeUInt16(buffer: Buffer, value: number, offset: number): void {
  buffer.writeUInt16LE(value, offset);
}

function writeUInt32(buffer: Buffer, value: number, offset: number): void {
  buffer.writeUInt32LE(value >>> 0, offset);
}

function findEndOfCentralDirectory(buffer: Buffer): EndOfCentralDirectory {
  const minOffset = Math.max(0, buffer.length - 0xffff - 22);

  for (let offset = buffer.length - 22; offset >= minOffset; offset -= 1) {
    if (readUInt32(buffer, offset) !== END_OF_CENTRAL_DIRECTORY_SIGNATURE) {
      continue;
    }

    const commentLength = readUInt16(buffer, offset + 20);
    if (offset + 22 + commentLength !== buffer.length) {
      continue;
    }

    const diskNumber = readUInt16(buffer, offset + 4);
    const centralDirectoryDisk = readUInt16(buffer, offset + 6);
    if (diskNumber !== 0 || centralDirectoryDisk !== 0) {
      throw new Error('Unsupported ZIP file: multi-disk archives are not supported.');
    }

    const entryCount = readUInt16(buffer, offset + 10);
    const centralDirectorySize = readUInt32(buffer, offset + 12);
    const centralDirectoryOffset = readUInt32(buffer, offset + 16);
    if (
      entryCount === 0xffff ||
      centralDirectorySize === MAX_UINT32 ||
      centralDirectoryOffset === MAX_UINT32
    ) {
      throw new Error('Unsupported ZIP file: ZIP64 archives are not supported.');
    }

    return {
      offset,
      centralDirectoryOffset,
      centralDirectorySize,
      entryCount
    };
  }

  throw new Error('Invalid ZIP file: end of central directory not found.');
}

function decodeEntryName(buffer: Buffer, offset: number, length: number, flags: number): string {
  const encoding = (flags & 0x0800) !== 0 ? 'utf8' : 'latin1';
  return buffer.subarray(offset, offset + length).toString(encoding);
}

function parseCentralDirectory(
  buffer: Buffer,
  eocd: EndOfCentralDirectory
): readonly CentralDirectoryEntry[] {
  const entries: CentralDirectoryEntry[] = [];
  let offset = eocd.centralDirectoryOffset;

  for (let index = 0; index < eocd.entryCount; index += 1) {
    if (readUInt32(buffer, offset) !== CENTRAL_DIRECTORY_HEADER_SIGNATURE) {
      throw new Error('Invalid ZIP file: central directory header not found.');
    }

    const generalPurposeBitFlag = readUInt16(buffer, offset + 8);
    const compressionMethod = readUInt16(buffer, offset + 10);
    const compressedSize = readUInt32(buffer, offset + 20);
    const uncompressedSize = readUInt32(buffer, offset + 24);
    const nameLength = readUInt16(buffer, offset + 28);
    const extraLength = readUInt16(buffer, offset + 30);
    const commentLength = readUInt16(buffer, offset + 32);
    const localHeaderOffset = readUInt32(buffer, offset + 42);

    if (
      compressedSize === MAX_UINT32 ||
      uncompressedSize === MAX_UINT32 ||
      localHeaderOffset === MAX_UINT32
    ) {
      throw new Error('Unsupported ZIP file: ZIP64 entries are not supported.');
    }

    const name = decodeEntryName(buffer, offset + 46, nameLength, generalPurposeBitFlag);
    const centralDirectoryLength = 46 + nameLength + extraLength + commentLength;

    entries.push({
      name,
      centralDirectoryOffset: offset,
      centralDirectoryLength,
      localHeaderOffset,
      compressionMethod,
      generalPurposeBitFlag
    });

    offset += centralDirectoryLength;
  }

  return entries;
}

function getLocalEntrySegments(
  entries: readonly CentralDirectoryEntry[],
  centralDirectoryOffset: number
): readonly LocalEntrySegment[] {
  const sorted = [...entries].sort((left, right) => left.localHeaderOffset - right.localHeaderOffset);

  return sorted.map((entry, index) => ({
    entry,
    start: entry.localHeaderOffset,
    end: sorted[index + 1]?.localHeaderOffset ?? centralDirectoryOffset
  }));
}

function crc32(data: Uint8Array): number {
  let crc = 0xffffffff;

  for (const byte of data) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }

  return (crc ^ 0xffffffff) >>> 0;
}

function buildReplacementLocalEntry(
  originalZip: Buffer,
  entry: CentralDirectoryEntry,
  replacementContent: Uint8Array
): { readonly segment: Buffer; readonly crc: number; readonly compressedSize: number; readonly size: number; readonly flags: number } {
  if (readUInt32(originalZip, entry.localHeaderOffset) !== LOCAL_FILE_HEADER_SIGNATURE) {
    throw new Error(`Invalid ZIP file: local header not found for '${entry.name}'.`);
  }

  if (entry.compressionMethod !== 0 && entry.compressionMethod !== 8) {
    throw new Error(
      `Unsupported ZIP compression method for '${entry.name}': ${entry.compressionMethod}.`
    );
  }

  const nameLength = readUInt16(originalZip, entry.localHeaderOffset + 26);
  const extraLength = readUInt16(originalZip, entry.localHeaderOffset + 28);
  const dataOffset = entry.localHeaderOffset + 30 + nameLength + extraLength;
  const localHeader = Buffer.from(originalZip.subarray(entry.localHeaderOffset, dataOffset));
  const compressedData =
    entry.compressionMethod === 0
      ? Buffer.from(replacementContent)
      : Buffer.from(deflateSync(replacementContent, { level: 6 }));
  const crc = crc32(replacementContent);
  const flags = entry.generalPurposeBitFlag & ~0x0008;

  writeUInt16(localHeader, flags, 6);
  writeUInt16(localHeader, entry.compressionMethod, 8);
  writeUInt32(localHeader, crc, 14);
  writeUInt32(localHeader, compressedData.length, 18);
  writeUInt32(localHeader, replacementContent.length, 22);

  return {
    segment: Buffer.concat([localHeader, compressedData]),
    crc,
    compressedSize: compressedData.length,
    size: replacementContent.length,
    flags
  };
}

function replaceZipEntryContent(
  zipFile: Buffer,
  entryName: string,
  replacementContent: Uint8Array
): Buffer {
  const eocd = findEndOfCentralDirectory(zipFile);
  const entries = parseCentralDirectory(zipFile, eocd);
  const targetEntry = entries.find((entry) => entry.name === entryName);

  if (!targetEntry) {
    throw new Error(`Invalid xlsx file: entry '${entryName}' not found.`);
  }

  const replacement = buildReplacementLocalEntry(zipFile, targetEntry, replacementContent);
  const localSegments = getLocalEntrySegments(entries, eocd.centralDirectoryOffset);
  const localOffsets = new Map<string, number>();
  const outputParts: Buffer[] = [];
  let cursor = 0;

  if (localSegments[0] && localSegments[0].start > 0) {
    outputParts.push(zipFile.subarray(0, localSegments[0].start));
    cursor = localSegments[0].start;
  }

  for (const localSegment of localSegments) {
    localOffsets.set(localSegment.entry.name, cursor);

    if (localSegment.entry.name === entryName) {
      outputParts.push(replacement.segment);
      cursor += replacement.segment.length;
      continue;
    }

    const originalSegment = zipFile.subarray(localSegment.start, localSegment.end);
    outputParts.push(originalSegment);
    cursor += originalSegment.length;
  }

  const centralDirectoryOffset = cursor;
  const centralDirectoryParts: Buffer[] = [];

  for (const entry of entries) {
    const centralDirectoryRecord = Buffer.from(
      zipFile.subarray(
        entry.centralDirectoryOffset,
        entry.centralDirectoryOffset + entry.centralDirectoryLength
      )
    );
    const localOffset = localOffsets.get(entry.name);
    if (localOffset === undefined) {
      throw new Error(`Invalid ZIP file: local offset not resolved for '${entry.name}'.`);
    }

    writeUInt32(centralDirectoryRecord, localOffset, 42);

    if (entry.name === entryName) {
      writeUInt16(centralDirectoryRecord, replacement.flags, 8);
      writeUInt16(centralDirectoryRecord, entry.compressionMethod, 10);
      writeUInt32(centralDirectoryRecord, replacement.crc, 16);
      writeUInt32(centralDirectoryRecord, replacement.compressedSize, 20);
      writeUInt32(centralDirectoryRecord, replacement.size, 24);
    }

    centralDirectoryParts.push(centralDirectoryRecord);
    cursor += centralDirectoryRecord.length;
  }

  const centralDirectory = Buffer.concat(centralDirectoryParts);
  const eocdRecord = Buffer.from(zipFile.subarray(eocd.offset));
  writeUInt32(eocdRecord, centralDirectory.length, 12);
  writeUInt32(eocdRecord, centralDirectoryOffset, 16);

  return Buffer.concat([...outputParts, centralDirectory, eocdRecord]);
}

export class WorkbookXmlEditor {
  public async upsertDefinedName(
    workbookPath: string,
    input: DefinedNameUpsertInput
  ): Promise<'created' | 'updated'> {
    const [result] = await this.upsertDefinedNames(workbookPath, [input]);
    if (!result) {
      throw new Error('No defined name was synchronized.');
    }
    return result.action;
  }

  public async upsertDefinedNames(
    workbookPath: string,
    inputs: readonly DefinedNameUpsertInput[]
  ): Promise<readonly DefinedNameUpsertResult[]> {
    const buffer = await readFile(workbookPath);
    const zipFile = Buffer.from(buffer);
    const entries = unzipSync(new Uint8Array(zipFile));
    const workbookXmlBytes = entries[WORKBOOK_XML_ENTRY];

    if (!workbookXmlBytes) {
      throw new Error(`Invalid xlsx file: entry '${WORKBOOK_XML_ENTRY}' not found.`);
    }

    const sheetNames = parseSheetNames(strFromU8(workbookXmlBytes));
    let workbookXml = strFromU8(workbookXmlBytes);
    const results: DefinedNameUpsertResult[] = [];

    for (const input of inputs) {
      const localSheetId = resolveLocalSheetId(input.scope, sheetNames);
      const result = upsertDefinedNameInXml(workbookXml, input, localSheetId);
      workbookXml = result.workbookXml;
      results.push({
        lambdaName: input.name,
        action: result.action
      });
    }

    const updatedZipFile = replaceZipEntryContent(zipFile, WORKBOOK_XML_ENTRY, strToU8(workbookXml));
    await writeFile(workbookPath, updatedZipFile);

    return results;
  }
}
