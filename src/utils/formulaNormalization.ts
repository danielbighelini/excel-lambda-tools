import { ensureLeadingEquals } from './fileName';

export function normalizeExcelInternalPrefixes(formula: string): string {
  let normalized = ensureLeadingEquals(formula);

  normalized = normalized.replace(/_xlfn\._xlws\./gi, '');
  normalized = normalized.replace(/_xlfn\./gi, '');
  normalized = normalized.replace(/_xlpm\./gi, '');
  normalized = normalized.replace(/_xlop\./gi, '');

  return normalized;
}
