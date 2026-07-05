import { ensureLeadingEquals } from '../utils/fileName';
import type { FormulaParseResult, FormulaParser } from './types';

const LAMBDA_PATTERN = /\bLAMBDA\s*\(/i;

export class FormulaParserService implements FormulaParser {
  public parse(name: string, formula: string): FormulaParseResult {
    const normalizedFormula = ensureLeadingEquals(formula);

    return {
      name: name.trim(),
      formula: normalizedFormula,
      isLambda: LAMBDA_PATTERN.test(normalizedFormula),
      metadata: {
        parameters: [],
        letVariables: [],
        dependencies: [],
        comments: []
      }
    };
  }
}
