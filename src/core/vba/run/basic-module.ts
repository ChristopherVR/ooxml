import { DEFAULT_VBA_MODEL_LIMITS } from '../limits';
import type { VbaRunModule } from './protocol';
import { VBA_NAME, VbaProtocolError } from './wire';

function checkModule(name: string, source: string) {
	if (!VBA_NAME.test(name)) throw new VbaProtocolError('Invalid module name.');
	if (source.length > DEFAULT_VBA_MODEL_LIMITS.maxModuleChars)
		throw new VbaProtocolError('The module exceeds the source limit.');
}

/** Select the interpreter's plain Basic mode without changing the original source. */
export function plainBasicModule(name: string, source: string): VbaRunModule {
	checkModule(name, source);
	let found = false;
	for (const match of source.matchAll(/^[^\r\n]+/gm)) {
		const line = match[0].trim();
		if (!line || /^(?:'|rem(?:\s|$))/i.test(line)) continue;
		if (!/^option\b/i.test(line)) break;
		if (!/^option[ \t]+vbasupport\b/i.test(line)) continue;
		if (found || !/^option[ \t]+vbasupport[ \t]+0[ \t]*(?:'.*)?$/i.test(line))
			throw new VbaProtocolError('Use basicVbaModule for Option VBASupport 1.');
		found = true;
	}
	return { name, kind: 'standard', dialect: 'basic', source };
}

/** Adapt explicitly supplied, VBA-compatible Basic source for the runner.
 * Leave line numbers unchanged and the original project entirely untouched. */
export function basicVbaModule(name: string, source: string): VbaRunModule {
	checkModule(name, source);
	const code = source.replace(/^\ufeff/, ' ');
	// Only a complete directive in the option header can select this dialect.
	// Never reinterpret strings, conditional branches or procedure bodies.
	for (const match of code.matchAll(/^[^\r\n]+/gm)) {
		const line = match[0].trim();
		if (!line || /^(?:'|rem(?:\s|$))/i.test(line)) continue;
		if (/^option[ \t]+vbasupport[ \t]+1[ \t]*(?:'.*)?$/i.test(line)) {
			const start = match.index;
			return {
				name,
				kind: 'standard',
				source: code.slice(0, start) + "'" + code.slice(start + 1),
			};
		}
		if (
			!/^option[ \t]+(?:explicit|base[ \t]+[01]|compare[ \t]+(?:text|binary))[ \t]*(?:'.*)?$/i.test(
				line,
			)
		)
			break;
	}
	throw new VbaProtocolError('Expected Option VBASupport 1 before module declarations.');
}
