// Builds every area. The tsc declarations for the strict areas, the tsup bundles (strict areas and
// pptx) and the pptx declaration bundle are independent, so they run concurrently; only the
// declaration merge needs all of them.
import { rmSync } from 'node:fs';
import { rewriteEsmDeclarationImports } from '../../../scripts/checks/esm-declarations.mjs';
import { missingImports } from '../../../scripts/checks/check-area-entry-imports.mjs';
import { uninitialisedVars } from '../../../scripts/checks/check-esm-initialisers.mjs';
import { runBuild as run } from './run-build.mjs';

rmSync('dist', { recursive: true, force: true });
rmSync('.types-pptx', { recursive: true, force: true });
await Promise.all([
	run('tsc', ['-p', 'tsconfig.build.json']),
	run('tsup', ['--config', 'tsup.config.ts']),
	run('tsup', ['--config', 'tsup.pptx.config.ts']),
	run('tsdown', ['--config', 'tsdown.pptx.config.ts']),
]);
await run('node', ['scripts/pptx/merge-declarations.mjs']);
rewriteEsmDeclarationImports('dist');
// Bundles take the shared areas from their published entries (scripts/shared-area-entries.ts);
// fail the build when one imports a name the entry does not export.
const missing = missingImports('dist');
if (missing.length) {
	const lines = missing.map(([file, name]) => `  ${file}: ${name}`);
	throw new Error(
		['Imports of names an ooxml-core entry does not export:', ...lines].join(
			String.fromCharCode(10),
		),
	);
}
// A hoisted `var` the bundler left without its assignment makes the functions that use it throw
// (`escapeAttr2 is not a function`) as soon as another bundle imports them from the entry.
const unassigned = uninitialisedVars('dist');
if (unassigned.length) {
	const lines = unassigned.map(([file, name]) => `  ${file}: ${name}`);
	throw new Error(
		['Top-level vars the ESM bundles never assign:', ...lines].join(String.fromCharCode(10)),
	);
}
