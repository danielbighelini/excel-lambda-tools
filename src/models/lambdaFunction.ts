export interface LambdaFunction {
  readonly name: string;
  readonly scope: string;
  readonly formula: string;
  readonly description?: string;
  readonly sourceWorkbookPath: string;
  readonly sourceDefinedNameRef: string;
  readonly rawFormulaSnapshot?: string;
}

export interface ParsedLambdaMetadata {
  readonly parameters: readonly string[];
  readonly letVariables: readonly string[];
  readonly dependencies: readonly string[];
  readonly comments: readonly string[];
  readonly documentationBlock?: string;
}
