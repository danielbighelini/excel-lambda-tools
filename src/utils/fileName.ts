export function sanitizeLambdaFileName(rawName: string): string {
  return rawName.replace(/[<>:\\"/|?*]/g, '_').trim();
}

export function ensureLeadingEquals(formula: string): string {
  const trimmed = formula.trim();
  return trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
}
