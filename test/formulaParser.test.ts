import { describe, expect, it } from 'vitest';
import { FormulaParserService } from '../src/parser';

describe('FormulaParserService', () => {
  const parser = new FormulaParserService();

  it('detects LAMBDA formulas', () => {
    const parsed = parser.parse('FX.NORMALIZE.TEXT', 'LAMBDA(text, TRIM(text))');

    expect(parsed.name).toBe('FX.NORMALIZE.TEXT');
    expect(parsed.formula).toBe('=LAMBDA(text, TRIM(text))');
    expect(parsed.isLambda).toBe(true);
  });

  it('ignores non-LAMBDA formulas', () => {
    const parsed = parser.parse('FX.NOT.LAMBDA', '=SUM(A1:A5)');

    expect(parsed.isLambda).toBe(false);
  });
});
