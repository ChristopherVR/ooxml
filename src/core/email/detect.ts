import { parseEml } from './eml';
import type { EmailReadOptions } from './limits';
import type { EmailMessage } from './model';
import { parseMsg } from './msg';

/** Read an `.eml` or `.msg` file, choosing the reader by its first bytes (a compound file is `.msg`). */
export function parseEmail(
	input: Uint8Array | ArrayBuffer,
	options: EmailReadOptions = {},
): EmailMessage {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const cfb = bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
	return cfb ? parseMsg(bytes, options) : parseEml(bytes, options);
}
