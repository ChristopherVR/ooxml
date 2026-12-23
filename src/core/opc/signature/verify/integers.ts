/** Big-integer helpers for the public key operations of signature verification. No secret is used. */

/** Unsigned big-endian bytes as a number; empty bytes are zero. */
export function bytesToBigInt(bytes: Uint8Array): bigint {
	const hex = Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
	return hex ? BigInt(`0x${hex}`) : 0n;
}

/** `base` to the power `exponent`, modulo `modulus`. */
export function modPow(base: bigint, exponent: bigint, modulus: bigint): bigint {
	let result = 1n;
	let factor = base % modulus;
	for (let rest = exponent; rest > 0n; rest >>= 1n) {
		if (rest & 1n) result = (result * factor) % modulus;
		factor = (factor * factor) % modulus;
	}
	return result;
}
