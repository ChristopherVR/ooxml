import type { Options } from 'tsup';

type EsbuildPlugin = NonNullable<Options['esbuildPlugins']>[number];

/** A comment on lines of its own, unless it is a licence or an instruction to a tool. */
const LINE = /^[ \t]*\/\/(?![!#]|.*@(?:license|preserve|vite)).*\n/gm;
const BLOCK =
	/^[ \t]*\/\*(?!!)(?:(?!\*\/|@license|@preserve|@vite|__PURE__|webpack)[\s\S])*\*\/[ \t]*\n/gm;

export const withoutComments = (code: string): string => code.replace(BLOCK, '').replace(LINE, '');

/**
 * Leaves the explanations out of a bundle. esbuild drops the comments between statements, but keeps
 * those inside them, and names the source file of each part: 5 KiB of the download of Word's model
 * that say nothing to who reads the bundle.
 *
 * What looks like a comment can be a line of a string, so a file is only changed when it is the same
 * program afterwards: both spellings, printed without comments and spaces, must be equal.
 */
export const stripComments: EsbuildPlugin = {
	name: 'strip-comments',
	setup(build) {
		const print = async (code: string) =>
			(await build.esbuild.transform(code, { minifyWhitespace: true, legalComments: 'inline' }))
				.code;
		build.onEnd(async ({ outputFiles = [] }) => {
			await Promise.all(
				outputFiles.map(async (file) => {
					if (!/\.m?js$/.test(file.path)) return;
					const short = withoutComments(file.text);
					if (short !== file.text && (await print(short)) === (await print(file.text)))
						file.contents = new TextEncoder().encode(short);
				}),
			);
		});
	},
};
