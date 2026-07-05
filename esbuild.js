/* eslint-disable @typescript-eslint/no-require-imports */
const esbuild = require('esbuild');

const watch = process.argv.includes('--watch');

async function runBuild() {
  const ctx = await esbuild.context({
    entryPoints: ['src/extension.ts'],
    bundle: true,
    format: 'cjs',
    platform: 'node',
    target: 'node20',
    outfile: 'dist/extension.js',
    external: ['vscode'],
    sourcemap: true,
    logLevel: 'info'
  });

  if (watch) {
    await ctx.watch();
    return;
  }

  await ctx.rebuild();
  await ctx.dispose();
}

runBuild().catch((error) => {
  console.error(error);
  process.exit(1);
});
