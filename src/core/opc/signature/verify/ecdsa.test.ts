import crypto from 'node:crypto';

import { describe, expect, it } from 'vitest';

import { ecParty } from '../test-support/ec';
import { readEcPublicKey, verifyEcdsa, type EcPublicKey } from './ecdsa';
import { bytesToBigInt } from './integers';
import { readCertificate } from './x509';

const message = new TextEncoder().encode('<SignedInfo/>');
const ORDER = {
	'P-256': 0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551n,
	'P-384':
		0xffffffffffffffffffffffffffffffffffffffffffffffffc7634d81f4372ddf581a0db248b0a77aecec196accc52973n,
};
const CURVES = ['P-256', 'P-384'] as const;

/** The signature as XML-DSig stores it, made by Node. */
const sign = (key: crypto.KeyObject, hash = 'sha256') =>
	new Uint8Array(crypto.sign(hash, message, { key, dsaEncoding: 'ieee-p1363' }));

const keyOf = (certificate: Uint8Array): EcPublicKey => readCertificate(certificate)!.ecPublicKey!;

const fixed = (value: bigint, size: number) =>
	Uint8Array.from(Buffer.from(value.toString(16).padStart(size * 2, '0'), 'hex'));

describe('the ECDSA key of a certificate', () => {
	it.each(CURVES)('is read with its curve and point (%s)', (curve) => {
		const { certificate, publicKey } = ecParty(curve);
		const jwk = publicKey.export({ format: 'jwk' });
		expect(keyOf(certificate)).toEqual({
			curve,
			x: bytesToBigInt(Buffer.from(jwk.x!, 'base64url')),
			y: bytesToBigInt(Buffer.from(jwk.y!, 'base64url')),
		});
		expect(readCertificate(certificate)!.rsaPublicKey).toBeUndefined();
	});

	it('is not read on another curve, in another form or off the curve', () => {
		expect(readCertificate(ecParty('P-521').certificate)).toMatchObject({
			subject: 'CN=OOXML Test EC Signer',
			ecPublicKey: undefined,
		});
		const { spki } = ecParty('P-256');
		const point = new Uint8Array(spki.subarray(spki.length - 65));
		const oid = '1.2.840.10045.3.1.7';
		expect(readEcPublicKey(oid, point)).toBeDefined();
		expect(readEcPublicKey('1.3.132.0.34', point)).toBeUndefined();
		expect(readEcPublicKey('constructor', point)).toBeUndefined();
		expect(readEcPublicKey(oid, Uint8Array.of(2, ...point.subarray(1, 33)))).toBeUndefined();
		const off = point.slice();
		off[64]! ^= 1;
		expect(readEcPublicKey(oid, off)).toBeUndefined();
	});
});

describe('verifyEcdsa', () => {
	it.each(CURVES.flatMap((curve) => ['SHA-256', 'SHA-384'].map((hash) => [curve, hash] as const)))(
		'accepts a %s signature with %s that Node made',
		(curve, hash) => {
			const party = ecParty(curve);
			const value = sign(party.privateKey, hash.replace('-', '').toLowerCase());
			expect(verifyEcdsa(keyOf(party.certificate), hash, message, value)).toBe(true);
		},
	);

	it('rejects a changed message, a changed signature, another key and another digest', () => {
		const party = ecParty('P-256');
		const key = keyOf(party.certificate);
		const value = sign(party.privateKey);
		const other = new TextEncoder().encode('<Other/>');
		expect(verifyEcdsa(key, 'SHA-256', other, value)).toBe(false);
		for (const index of [0, 31, 32, 63]) {
			const flipped = value.slice();
			flipped[index]! ^= 1;
			expect(verifyEcdsa(key, 'SHA-256', message, flipped)).toBe(false);
		}
		expect(verifyEcdsa(keyOf(ecParty('P-256').certificate), 'SHA-256', message, value)).toBe(false);
		expect(verifyEcdsa(key, 'SHA-384', message, value)).toBe(false);
		expect(verifyEcdsa(key, 'none', message, value)).toBe(false);
	});

	it.each(CURVES)(
		'rejects values outside the range of the order, and the DER form (%s)',
		(curve) => {
			const party = ecParty(curve);
			const key = keyOf(party.certificate);
			const size = curve === 'P-256' ? 32 : 48;
			const value = sign(party.privateKey);
			const [r, s] = [value.slice(0, size), value.slice(size)];
			const zero = new Uint8Array(size);
			const order = fixed(ORDER[curve], size);
			for (const [first, second] of [
				[zero, s],
				[r, zero],
				[zero, zero],
				[order, s],
				[r, order],
			])
				expect(verifyEcdsa(key, 'SHA-256', message, Uint8Array.of(...first!, ...second!))).toBe(
					false,
				);
			const der = new Uint8Array(crypto.sign('sha256', message, party.privateKey));
			expect(verifyEcdsa(key, 'SHA-256', message, der)).toBe(false);
			expect(verifyEcdsa(key, 'SHA-256', message, value.slice(0, -1))).toBe(false);
			expect(verifyEcdsa(key, 'SHA-256', message, new Uint8Array())).toBe(false);
		},
	);

	it.each([1n, 2n, ORDER['P-256'] - 1n])(
		'computes with a key that is a small multiple of the base point (%s)',
		(secret) => {
			// The sum of the base point and such a key is a doubling, or the point at infinity.
			const ecdh = crypto.createECDH('prime256v1');
			ecdh.setPrivateKey(fixed(secret, 32));
			const point = new Uint8Array(ecdh.getPublicKey());
			const url = (value: Uint8Array) => Buffer.from(value).toString('base64url');
			const privateKey = crypto.createPrivateKey({
				format: 'jwk',
				key: {
					kty: 'EC',
					crv: 'P-256',
					d: url(fixed(secret, 32)),
					x: url(point.subarray(1, 33)),
					y: url(point.subarray(33)),
				},
			});
			const key = readEcPublicKey('1.2.840.10045.3.1.7', point)!;
			expect(verifyEcdsa(key, 'SHA-256', message, sign(privateKey))).toBe(true);
		},
	);
});
