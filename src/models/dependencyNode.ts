export interface DependencyNode {
  readonly lambdaName: string;
  readonly dependsOn: readonly string[];
  readonly dependedBy: readonly string[];
}
