export interface FormulaLocalizationMap {
  readonly functions: Readonly<Record<string, string>>;
  readonly booleans: Readonly<Record<string, string>>;
}

export const EMPTY_LOCALIZATION_MAP: FormulaLocalizationMap = {
  functions: {},
  booleans: {}
};

function normalizeMap(input: Readonly<Record<string, string>>): Readonly<Record<string, string>> {
  const result: Record<string, string> = {};
  for (const [key, value] of Object.entries(input)) {
    result[key.toUpperCase()] = value;
  }
  return result;
}

function replaceFunctionNames(
  formula: string,
  map: Readonly<Record<string, string>>
): string {
  return formula.replace(/\b([A-Z][A-Z0-9._]*)\b(?=\s*\()/g, (fullMatch, token: string) => {
    const mapped = map[token.toUpperCase()];
    return mapped ?? fullMatch;
  });
}

function replaceBooleanLiterals(
  formula: string,
  map: Readonly<Record<string, string>>
): string {
  return formula.replace(/\b(TRUE|FALSE)\b/gi, (fullMatch, token: string) => {
    const mapped = map[token.toUpperCase()];
    return mapped ?? fullMatch;
  });
}

export function mergeLocalizationMaps(
  baseMap: FormulaLocalizationMap,
  overrideMap?: Partial<FormulaLocalizationMap>
): FormulaLocalizationMap {
  if (!overrideMap) {
    return {
      functions: normalizeMap(baseMap.functions),
      booleans: normalizeMap(baseMap.booleans)
    };
  }

  return {
    functions: normalizeMap({
      ...baseMap.functions,
      ...(overrideMap.functions ?? {})
    }),
    booleans: normalizeMap({
      ...baseMap.booleans,
      ...(overrideMap.booleans ?? {})
    })
  };
}

export function localizeFormulaPreview(
  canonicalFormula: string,
  localizationMap: FormulaLocalizationMap
): string {
  const withLocalizedFunctions = replaceFunctionNames(canonicalFormula, localizationMap.functions);
  return replaceBooleanLiterals(withLocalizedFunctions, localizationMap.booleans);
}
