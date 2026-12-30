import { parseArgs } from 'node:util';

/** The shared CLI flags. Keep the original positional forms and reject empty or unknown options. */
export function parseAutomationArgs(args: string[], combined = false) {
	const { values, positionals } = parseArgs({
		args,
		options: {
			root: { type: 'string' },
			'read-only': { type: 'boolean' },
			formats: { type: 'string' },
		},
		allowPositionals: true,
	});
	const rootDir = values.root ?? positionals.shift();
	const selected = combined ? (values.formats ?? positionals.shift()) : undefined;
	if (!combined && values.formats !== undefined)
		throw new Error('--formats is for ooxml-tools only');
	if (positionals.length) throw new Error('Unexpected positional argument');
	if (rootDir !== undefined && !rootDir.trim())
		throw new Error('Specify a non-empty --root directory');
	const formats = selected?.split(',').map((format) => format.trim());
	if (formats?.includes('')) throw new Error('Specify a non-empty --formats list');
	return { rootDir, readOnly: values['read-only'] ?? false, ...(formats && { formats }) };
}
