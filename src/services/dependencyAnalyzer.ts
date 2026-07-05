import type { DependencyNode, LambdaFunction } from '../models';

export class DependencyAnalyzer {
  public buildGraph(lambdas: readonly LambdaFunction[]): readonly DependencyNode[] {
    const nodes = new Map<string, DependencyNode>();

    for (const lambda of lambdas) {
      nodes.set(lambda.name, {
        lambdaName: lambda.name,
        dependsOn: [],
        dependedBy: []
      });
    }

    return [...nodes.values()];
  }
}
