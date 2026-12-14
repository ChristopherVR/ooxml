import { DEFAULT_VBA_MODEL_LIMITS } from '../limits';
import type { VbaRunModule } from './protocol';
import { VBA_NAME, VbaProtocolError } from './wire';

/** Adapt explicitly supplied, VBA-compatible Basic source for the runner.
 * Leave line numbers unchanged and the original project entirely untouched. */
export function basicVbaModule(name: string, source: string): VbaRunModule {
	if (!VBA_NAME.test(name)) throw new VbaProtocolError('Invalid module name.');
	if (source.length > DEFAULT_VBA_MODEL_LIMITS.maxModuleChars)
		throw new VbaProtocolError('The module exceeds the source limit.');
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
