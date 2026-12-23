// Reading the password verifier of `w:documentProtection`, apart from checking a password against it
// (`protection.ts`): every document's settings are read, and the digests are needed only to stop or
// start a protection.
import type { ProtectionPassword } from './form-field-model';
import { getW, type XmlElement } from './xml';

/** `w:cryptAlgorithmSid` values and the digest each names (ECMA-376 Part 4, 17.15.1.29). */
const DIGEST_BY_SID: Readonly<Record<number, string>> = {
	1: 'MD2',
	2: 'MD4',
	3: 'MD5',
	4: 'SHA-1',
	7: 'RIPEMD-128',
	8: 'RIPEMD-160',
	12: 'SHA-256',
	13: 'SHA-384',
	14: 'SHA-512',
};

const integer = (value: string | undefined): number | undefined => {
	const number = value === undefined ? NaN : Number(value);
	return Number.isInteger(number) ? number : undefined;
};

/**
 * The password verifier of a `w:documentProtection` element. `unverifiable` is set when the
 * element has a hash this code cannot check (Word 97's 4-byte hash, an unknown algorithm).
 */
export function readProtectionPassword(element: XmlElement): {
	password?: ProtectionPassword;
	unverifiable?: true;
} {
	const hashValue = getW(element, 'hashValue');
	const saltValue = getW(element, 'saltValue');
	const algorithmName = getW(element, 'algorithmName');
	if (hashValue && saltValue && algorithmName) {
		const spinCount = integer(getW(element, 'spinCount'));
		return {
			password: {
				algorithmName,
				hashValue,
				saltValue,
				...(spinCount !== undefined && { spinCount }),
			},
		};
	}
	const hash = getW(element, 'hash');
	if (!hash) return {};
	const sid = integer(getW(element, 'cryptAlgorithmSid'));
	const salt = getW(element, 'salt');
	const digest = sid === undefined ? undefined : DIGEST_BY_SID[sid];
	if (sid === undefined || !digest || !salt) return { unverifiable: true };
	const spinCount = integer(getW(element, 'cryptSpinCount'));
	return {
		password: {
			algorithmName: digest,
			hashValue: hash,
			saltValue: salt,
			...(spinCount !== undefined && { spinCount }),
			word: { algorithmSid: sid },
		},
	};
}
