import { describe, expect, it } from 'vitest';
import {
  localizeFormulaPreview,
  mergeLocalizationMaps
} from '../src/utils/formulaLocalization';

describe('localizeFormulaPreview', () => {
  const ptBrMap = mergeLocalizationMaps(
    {
      functions: {
        IF: 'SE',
        FILTER: 'FILTRAR'
      },
      booleans: {
        TRUE: 'VERDADEIRO',
        FALSE: 'FALSO'
      }
    },
    undefined
  );

  it('localizes known function and boolean tokens', () => {
    const input = '=LAMBDA(value, IF(TRUE, FILTER(value, TRUE), FALSE))';
    const localized = localizeFormulaPreview(input, ptBrMap);

    expect(localized).toContain('LAMBDA');
    expect(localized).toContain('SE(');
    expect(localized).toContain('FILTRAR(');
    expect(localized).toContain('VERDADEIRO');
    expect(localized).toContain('FALSO');
  });

  it('keeps unknown tokens unchanged (fallback)', () => {
    const input = '=CUSTOMFUNC(A1, B1)';
    const localized = localizeFormulaPreview(input, ptBrMap);

    expect(localized).toBe('=CUSTOMFUNC(A1, B1)');
  });
});
