import { readFile, writeFile } from 'node:fs/promises';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const WORKBOOK_XML_ENTRY = 'xl/workbook.xml';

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

function resolveLocalSheetId(scope: string, sheetNames: string[]): number | undefined {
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

function buildDefinedNameElement(
  name: string,
  formula: string,
  localSheetId: number | undefined,
  comment: string | undefined
): string {
  let attrs = `name="${xmlEscape(name)}"`;
  if (localSheetId !== undefined) {
    attrs += ` localSheetId="${localSheetId}"`;
  }
  if (comment !== undefined) {
    attrs += ` comment="${xmlEscape(comment)}"`;
  }
  return `<definedName ${attrs}>${xmlEscape(formula)}</definedName>`;
}

function nameExistsInXml(workbookXml: string, name: string): boolean {
  return new RegExp(`<definedName[^>]*\\bname="${regexEscape(xmlEscape(name))}"`, '').test(
    workbookXml
  );
}

function upsertDefinedNameInXml(
  workbookXml: string,
  name: string,
  formula: string,
  localSheetId: number | undefined,
  comment: string | undefined
): string {
  const element = buildDefinedNameElement(name, formula, localSheetId, comment);
  const escapedName = regexEscape(xmlEscape(name));

  const existingPattern = new RegExp(
    `<definedName[^>]*\\bname="${escapedName}"[^>]*(?:/>|>[\\s\\S]*?</definedName>)`
  );

  if (existingPattern.test(workbookXml)) {
    return workbookXml.replace(existingPattern, element);
  }

  // Append into existing self-closing <definedNames/>
  if (/<definedNames\s*\/>/.test(workbookXml)) {
    return workbookXml.replace(/<definedNames\s*\/>/, `<definedNames>${element}</definedNames>`);
  }

  // Append before closing </definedNames>
  if (/<definedNames[\s>]/.test(workbookXml)) {
    return workbookXml.replace('</definedNames>', `${element}</definedNames>`);
  }

  // No <definedNames> element — insert before </workbook>
  return workbookXml.replace('</workbook>', `<definedNames>${element}</definedNames></workbook>`);
}

export class WorkbookXmlEditor {
  async upsertDefinedName(
    workbookPath: string,
    name: string,
    formula: string,
    scope: string,
    comment: string | undefined
  ): Promise<'created' | 'updated'> {
    const buffer = await readFile(workbookPath);
    const entries = unzipSync(new Uint8Array(buffer));

    const workbookXmlBytes = entries[WORKBOOK_XML_ENTRY];
    if (!workbookXmlBytes) {
      throw new Error(`Invalid xlsx file: entry '${WORKBOOK_XML_ENTRY}' not found.`);
    }

    const workbookXml = strFromU8(workbookXmlBytes);
    const sheetNames = parseSheetNames(workbookXml);
    const localSheetId = resolveLocalSheetId(scope, sheetNames);
    const action: 'created' | 'updated' = nameExistsInXml(workbookXml, name) ? 'updated' : 'created';

    const modifiedXml = upsertDefinedNameInXml(workbookXml, name, formula, localSheetId, comment);

    entries[WORKBOOK_XML_ENTRY] = strToU8(modifiedXml);

    const zipped = zipSync(entries, { level: 6 });
    await writeFile(workbookPath, Buffer.from(zipped));

    return action;
  }
}
