import type { ParsedLambdaMetadata } from '../models';

export interface FormulaParseResult {
  readonly name: string;
  readonly formula: string;
  readonly isLambda: boolean;
  readonly metadata: ParsedLambdaMetadata;
}

export interface FormulaParser {
  parse(name: string, formula: string): FormulaParseResult;
}
