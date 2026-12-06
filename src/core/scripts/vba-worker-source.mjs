import { join } from 'node:path';

/**
 * Builds the classic script the sandbox starts from a blob URL.
 * @param {string} coreRoot
 * @param {Pick<typeof import('esbuild'), 'build'>} esbuild
 */
export async function buildVbaWorkerSource(coreRoot, esbuild) {
	const result = await esbuild.build({
		entryPoints: [join(coreRoot, 'vba', 'worker', 'index.ts')],
		absWorkingDir: coreRoot,
		bundle: true,
		write: false,
		format: 'iife',
		platform: 'browser',
		target: 'es2022',
		minify: true,
		legalComments: 'none',
		tsconfig: join(coreRoot, 'tsconfig.build.json'),
	});
	const source = result.outputFiles[0]?.text;
	if (!source) throw new Error('The VBA Worker bundle is empty.');
	if (/\b(?:eval|Function)\s*\(|importScripts|fetch\s*\(|XMLHttpRequest|WebSocket/.test(source))
		throw new Error('The VBA Worker bundle reaches eval, Function or the network.');
	return source;
}
