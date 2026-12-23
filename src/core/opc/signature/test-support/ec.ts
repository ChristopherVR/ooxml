/**
 * ECDSA certificates for tests, generated for the test run: node-forge writes only RSA ones, so the
 * few DER values a certificate needs are put together here. No key or certificate is ever stored.
 */
import crypto from 'node:crypto';

import { webCryptoPackageSigner, type PackageSigner } from '../sign/signer';

const der = (tag: number, ...content: Uint8Array[]): Buffer => {
	const body = Buffer.concat(content);
	const { length } = body;
	const size =
		length < 0x80 ? [length] : length < 0x100 ? [0x81, length] : [0x82, length >> 8, length & 0xff];
	return Buffer.concat([Buffer.from([tag, ...size]), body]);
};

const bytes = (hex: string) => Buffer.from(hex, 'hex');
const sequence = (...content: Uint8Array[]) => der(0x30, ...content);

const name = (commonName: string) =>
	sequence(der(0x31, sequence(bytes('0603550403'), der(0x0c, Buffer.from(commonName)))));

const time = (offsetDays: number) => {
	const date = new Date(Date.now() + offsetDays * 24 * 3600 * 1000);
	return der(0x17, Buffer.from(`${date.toISOString().replace(/\D/gu, '').slice(2, 14)}Z`));
};

/** A self-signed certificate over `subjectPublicKeyInfo`, signed by `key` (ecdsa-with-SHA256). */
export function certificateFor(
	subjectPublicKeyInfo: Uint8Array,
	key: crypto.KeyObject,
	commonName = 'OOXML Test EC Signer',
): Uint8Array {
	const algorithm = sequence(bytes('06082a8648ce3d040302'));
	const tbs = sequence(
		der(0xa0, bytes('020102')),
		bytes('02011f'),
		algorithm,
		name(commonName),
		sequence(time(-1), time(365)),
		name(commonName),
		subjectPublicKeyInfo,
	);
	const signature = crypto.sign('sha256', tbs, key);
	return new Uint8Array(sequence(tbs, algorithm, der(0x03, bytes('00'), signature)));
}

/** An ECDSA key pair on `curve` with its certificate. */
export function ecParty(curve: 'P-256' | 'P-384' | 'P-521') {
	const { privateKey, publicKey } = crypto.generateKeyPairSync('ec', { namedCurve: curve });
	const spki = publicKey.export({ type: 'spki', format: 'der' });
	return { privateKey, publicKey, spki, certificate: certificateFor(spki, privateKey) };
}

/** A Web Crypto signer over an {@link ecParty}, as a host makes one from an imported key. */
export async function ecSigner(
	{ privateKey, certificate }: ReturnType<typeof ecParty>,
	curve: 'P-256' | 'P-384',
): Promise<PackageSigner> {
	const key = await globalThis.crypto.subtle.importKey(
		'pkcs8',
		new Uint8Array(privateKey.export({ type: 'pkcs8', format: 'der' })),
		{ name: 'ECDSA', namedCurve: curve },
		false,
		['sign'],
	);
	return webCryptoPackageSigner(key, certificate);
}
