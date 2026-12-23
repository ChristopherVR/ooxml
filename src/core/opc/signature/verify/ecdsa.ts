/**
 * ECDSA signature verification (FIPS 186-5, section 6.4.2) over the NIST curves P-256 and P-384 in
 * pure TypeScript. Only the public operation runs here, so no secret is involved and timing reveals
 * nothing.
 *
 * The curve comes from the certificate's key and never from the signature: a key is accepted only
 * when it names one of the two curves and its point lies on that curve.
 */

import { digestSync } from '../../../digest/index';
import { bytesToBigInt, modPow } from './integers';

export type EcCurveName = 'P-256' | 'P-384';

interface Curve {
	/** The field prime, the order of the base point and the coefficient b; a is always -3. */
	p: bigint;
	n: bigint;
	b: bigint;
	/** The base point. */
	g: Point;
	/** Bytes of a coordinate, and of the order: both curves have as many bits in each. */
	size: number;
}

/** A point in Jacobian coordinates; `z` is zero for the point at infinity. */
type Point = readonly [x: bigint, y: bigint, z: bigint];

const INFINITY: Point = [1n, 1n, 0n];

/** SEC 2 (secp256r1 and secp384r1). */
const CURVES: Readonly<Record<EcCurveName, Curve>> = {
	'P-256': {
		p: 0xffffffff00000001000000000000000000000000ffffffffffffffffffffffffn,
		n: 0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551n,
		b: 0x5ac635d8aa3a93e7b3ebbd55769886bc651d06b0cc53b0f63bce3c3e27d2604bn,
		g: [
			0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296n,
			0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5n,
			1n,
		],
		size: 32,
	},
	'P-384': {
		p: 0xfffffffffffffffffffffffffffffffffffffffffffffffffffffffffffffffeffffffff0000000000000000ffffffffn,
		n: 0xffffffffffffffffffffffffffffffffffffffffffffffffc7634d81f4372ddf581a0db248b0a77aecec196accc52973n,
		b: 0xb3312fa7e23ee7e4988e056be3f82d19181d9c6efe8141120314088f5013875ac656398d8a2ed19d2a85c8edd3ec2aefn,
		g: [
			0xaa87ca22be8b05378eb1c71ef320ad746e1d3b628ba79b9859f741e082542a385502f25dbf55296c3a545e3872760ab7n,
			0x3617de4a96262c6f5d9e98bf9292dc29f8f41dbd289a147ce9da3113b5f0b8c00a60b1ce1d7e819d7a431d7c90ea0e5fn,
			1n,
		],
		size: 48,
	},
};

/** The `namedCurve` object identifiers of a certificate key (RFC 5480, section 2.1.1.1). */
const CURVE_OIDS: Readonly<Record<string, EcCurveName>> = {
	'1.2.840.10045.3.1.7': 'P-256',
	'1.3.132.0.34': 'P-384',
};

/** An ECDSA public key: a point that was checked to lie on its curve. */
export interface EcPublicKey {
	curve: EcCurveName;
	x: bigint;
	y: bigint;
}

const mod = (value: bigint, modulus: bigint): bigint => {
	const rest = value % modulus;
	return rest < 0n ? rest + modulus : rest;
};

/**
 * The key a certificate gives as an uncompressed point (`04 || x || y`) on the curve `oid` names;
 * undefined for another curve, another encoding or a point that is not on the curve.
 */
export function readEcPublicKey(oid: string, encoded: Uint8Array): EcPublicKey | undefined {
	const curve = Object.hasOwn(CURVE_OIDS, oid) ? CURVE_OIDS[oid] : undefined;
	if (!curve) return undefined;
	const { p, b, size } = CURVES[curve];
	if (encoded.length !== 1 + 2 * size || encoded[0] !== 4) return undefined;
	const x = bytesToBigInt(encoded.subarray(1, 1 + size));
	const y = bytesToBigInt(encoded.subarray(1 + size));
	// y^2 = x^3 - 3x + b. The curves have a prime order, so any such point is a valid key.
	if (x >= p || y >= p || mod(y * y - (x * x - 3n) * x - b, p) !== 0n) return undefined;
	return { curve, x, y };
}

function double([x, y, z]: Point, p: bigint): Point {
	const delta = (z * z) % p;
	const gamma = (y * y) % p;
	const beta = (x * gamma) % p;
	const alpha = mod(3n * (x - delta) * (x + delta), p);
	const x3 = mod(alpha * alpha - 8n * beta, p);
	return [
		x3,
		mod(alpha * (4n * beta - x3) - 8n * gamma * gamma, p),
		mod((y + z) * (y + z) - gamma - delta, p),
	];
}

function add(left: Point, right: Point, p: bigint): Point {
	const [x1, y1, z1] = left;
	const [x2, y2, z2] = right;
	if (z1 === 0n) return right;
	if (z2 === 0n) return left;
	const z1z1 = (z1 * z1) % p;
	const z2z2 = (z2 * z2) % p;
	const u1 = (x1 * z2z2) % p;
	const s1 = (y1 * z2 * z2z2) % p;
	const h = mod(x2 * z1z1 - u1, p);
	const r = mod(y2 * z1 * z1z1 - s1, p);
	if (h === 0n) return r === 0n ? double(left, p) : INFINITY;
	const hh = (h * h) % p;
	const hhh = (h * hh) % p;
	const v = (u1 * hh) % p;
	const x3 = mod(r * r - hhh - 2n * v, p);
	return [x3, mod(r * (v - x3) - s1 * hhh, p), (h * z1 * z2) % p];
}

/** `u1 * G + u2 * Q`, both multiples in one pass over their bits. */
function combine(u1: bigint, u2: bigint, q: Point, { p, g, size }: Curve): Point {
	const both = add(g, q, p);
	let result = INFINITY;
	for (let bit = BigInt(size * 8 - 1); bit >= 0n; bit -= 1n) {
		result = double(result, p);
		const first = (u1 >> bit) & 1n;
		const second = (u2 >> bit) & 1n;
		if (first || second) result = add(result, first && second ? both : first ? g : q, p);
	}
	return result;
}

/**
 * Whether `signature` is a valid ECDSA signature of `message` under `key` with the digest `hash`.
 * The value is the one XML-DSig stores (section 6.4.3): `r` and `s` after each other, each as long
 * as the order of the curve. The DER form other protocols use is refused.
 */
export function verifyEcdsa(
	key: EcPublicKey,
	hash: string,
	message: Uint8Array,
	signature: Uint8Array,
): boolean {
	const curve = CURVES[key.curve];
	const { p, n, size } = curve;
	const digest = digestSync(hash, message);
	if (!digest || signature.length !== 2 * size) return false;
	const r = bytesToBigInt(signature.subarray(0, size));
	const s = bytesToBigInt(signature.subarray(size));
	if (r === 0n || r >= n || s === 0n || s >= n) return false;
	// The leftmost bits of the digest, as many as the order has.
	const e = bytesToBigInt(digest.subarray(0, size));
	const w = modPow(s, n - 2n, n);
	const [x, , z] = combine((e * w) % n, (r * w) % n, [key.x, key.y, 1n], curve);
	if (z === 0n) return false;
	const inverse = modPow(z, p - 2n, p);
	return ((x * inverse * inverse) % p) % n === r;
}
