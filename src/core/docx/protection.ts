// Document protection (`w:documentProtection`): checking a typed password against its verifier (read
// in `protection-read.ts`) and making a new one. Word writes the verifier as `w:cryptAlgorithmSid`,
// `w:hash`, `w:salt` and `w:cryptSpinCount`; ISO 29500 also allows `w:algorithmName`,
// `w:hashValue`, `w:saltValue` and `w:spinCount`. Both use the ECMA-376 password spin from
// `ooxml-core/digest`, the one the Excel sheet protection uses.
import { hashPassword, verifyPasswordHash } from '../digest/index';
import type { DocumentProtection, ProtectionPassword } from './form-field-model';
import { verifyLegacyProtectionPassword } from './protection-legacy';

const SPIN_COUNT = 100_000;

/**
 * Whether `password` stops the protection: true when there is no password to check, false for a
 * wrong password and `undefined` when the verifier uses a digest or form this code cannot check
 * (the protection then cannot be stopped, so a document is never unprotected by mistake).
 */
export function verifyProtectionPassword(
	protection: DocumentProtection | undefined,
	password: string,
): boolean | undefined {
	if (protection?.unverifiablePassword) return undefined;
	if (!protection?.password) return true;
	// Word's own `cryptAlgorithmSid` hash spins the old binary formats' key of the password.
	if (protection.password.word)
		return verifyLegacyProtectionPassword(password, protection.password);
	return verifyPasswordHash(password, protection.password);
}

/** A new random salt, base64. */
function randomSalt(): string {
	const bytes = new Uint8Array(16);
	globalThis.crypto.getRandomValues(bytes);
	let binary = '';
	for (const byte of bytes) binary += String.fromCharCode(byte);
	return btoa(binary);
}

/**
 * A verifier for `password` in the ISO 29500 form (`w:algorithmName`, `w:hashValue`,
 * `w:saltValue`, `w:spinCount`): SHA-512, 100,000 rounds, a random salt. Word unprotects a
 * document with it (checked with desktop Word through COM), so it can be used to stop protection
 * in Word. `undefined` for an empty password, which Word treats as none.
 */
export function createProtectionPassword(
	password: string,
	saltValue: string = randomSalt(),
): ProtectionPassword | undefined {
	if (!password) return undefined;
	const options = { algorithmName: 'SHA-512', saltValue, spinCount: SPIN_COUNT };
	const hashValue = hashPassword(password, options);
	return hashValue ? { ...options, hashValue } : undefined;
}

/** Starts enforcing `edit` (with `password`, if any), keeping the formatting restriction. */
export function enforceProtection(
	edit: DocumentProtection['edit'],
	options: { password?: string; formatting?: boolean; salt?: string } = {},
): DocumentProtection {
	const password = options.password
		? createProtectionPassword(options.password, options.salt)
		: undefined;
	return {
		edit,
		enforced: true,
		...(options.formatting && { formatting: true }),
		...(password && { password }),
	};
}
