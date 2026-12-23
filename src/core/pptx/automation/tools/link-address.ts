import { hyperlinkPolicy } from '../../../opc/safe-href';

/** The longest address and tip a tool or script gives a link. */
export const MAX_LINK_ADDRESS = 4_096;
export const MAX_LINK_TIP = 1_024;

/** What a link of an address needs: how it is opened, as in `https:` or `mailto:`. */
const SCHEME = /^[a-z][a-z0-9+.-]+:/iu;

/** Why an address cannot be that of a link, if so. A path or a bare host name has no scheme. */
export function linkAddressRefusal(address: string): string | undefined {
	if (address.length > MAX_LINK_ADDRESS)
		return `The address is longer than ${MAX_LINK_ADDRESS} characters`;
	const { store, reason } = hyperlinkPolicy(address);
	if (!store) return reason === 'empty' ? 'A link needs an address' : 'A link cannot go there';
	const trimmed = address.trim();
	if (!SCHEME.test(trimmed) || /\s/u.test(trimmed))
		return 'Expected a full address such as https://example.com/a%20page, without spaces';
	// Not an address but a command to PowerPoint, which can start a program.
	return trimmed.toLowerCase().startsWith('ppaction:')
		? 'An address cannot be an action'
		: undefined;
}
