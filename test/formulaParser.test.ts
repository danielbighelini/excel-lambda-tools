import { describe, expect, it } from 'vitest';
import { FormulaParserService } from '../src/parser';
import { compileExcelFormula } from '../src/excel/workbookXmlEditor';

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

describe('compileExcelFormula', () => {
  it('prefixes future sheet functions and parameter variables', () => {
    const clean = 'LAMBDA(texto,delimitador,LET(_texto, TEXT(texto, "@"), _resultado, TOCOL(TEXTSPLIT(_texto, , delimitador, TRUE)), _resultado))';
    const compiled = compileExcelFormula(clean);
    expect(compiled).toBe('_xlfn.LAMBDA(_xlpm.texto,_xlpm.delimitador,_xlfn.LET(_xlpm._texto, TEXT(_xlpm.texto, "@"), _xlpm._resultado, _xlfn.TOCOL(_xlfn.TEXTSPLIT(_xlpm._texto, , _xlpm.delimitador, TRUE)), _xlpm._resultado))');
  });

  it('ignores standard functions and preserves absolute references', () => {
    const clean = 'LAMBDA(val, val & $A$1)';
    const compiled = compileExcelFormula(clean);
    expect(compiled).toBe('_xlfn.LAMBDA(_xlpm.val, _xlpm.val & $A$1)');
  });
});
