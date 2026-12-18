/**
 * The Whirlpool T-table's base column (`TABLE0`, ISO/IEC 10118-3:2004 final revision), computed
 * from the S-box and the first row of the round's circulant MDS matrix. Only the 256 S-box bytes
 * ship: the 64-bit constants they expand to are eight times that and do not compress. The bytes
 * are the leading byte of each constant in RHash's public-domain reference
 * `librhash/whirlpool_sbox.c`, machine-extracted to eliminate copy errors.
 * `whirlpool-table.ts` derives the other seven T-tables from this one.
 *
 * @module digest/whirlpool-sbox
 */
const SBOX =
	'1823c6e887b8014f36a6d2f5796f915260bc9b8ea30c7b351de0d7c22e4bfe57' +
	'157737e59ff04ada58c9290ab1a06b85bd5d10f4cb3e0567e427418ba77d95d8' +
	'fbee7c66dd17479eca2dbf07ad5a83336302aa71c81949d9f2e35b889a2632b0' +
	'e90fd580becd3448ff7a905f20681aaeb454932264f173124008c3ecdba18d3d' +
	'9700cf2b7682d61bb5af6a5045f330ef3f55a2ea65ba2fc0de1cfd4d9275068a' +
	'b2e60e1f62d4a896f9c525598472394c5e78388cd1a5e261b3219c1e43c7fc04' +
	'51996d0dfadf7e243babce118f4eb7eb3c8194f7b9132cd3e76ec40356447fa9' +
	'2abbc153dc0b9d6c3174f646ac8914e1163a690970b6d0edcc4298a4285cf886';

/** The first row of the diffusion matrix, most significant byte first. */
const DIFFUSION = [1, 1, 4, 1, 8, 5, 2, 9] as const;

/** Product in GF(2^8) modulo the cipher's polynomial, x^8 + x^4 + x^3 + x^2 + 1. */
function multiply(value: number, factor: number): number {
	let product = 0;
	for (let bit = value, rest = factor; rest; rest >>= 1) {
		if (rest & 1) product ^= bit;
		bit = (bit << 1) ^ (bit & 0x80 ? 0x11d : 0);
	}
	return product;
}

/** `TABLE0[x]`: the final-revision S-box substitution of byte `x`, diffused
 * through the round's MDS matrix and packed into a single 64-bit word. */
export const TABLE0: readonly bigint[] = Array.from({ length: 256 }, (_, x) => {
	const substituted = Number.parseInt(SBOX.slice(x * 2, x * 2 + 2), 16);
	return DIFFUSION.reduce(
		(word, factor) => (word << 8n) | BigInt(multiply(substituted, factor)),
		0n,
	);
});
