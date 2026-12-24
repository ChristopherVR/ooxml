/**
 * OCSP (Online Certificate Status Protocol) revocation checking for OOXML
 * digital signature certificates.
 *
 * Node-only: depends on `node:crypto`, `node:dns`, `fetch`, and `node-forge`.
 */

import crypto from 'node:crypto';

import forge from 'node-forge';

import { readCertificateIdBytes } from '../../opc/signature/verify/x509';
import { httpPost, type OcspNetworkOptions } from './ocsp-network';
import type { CertificateRevocationStatus } from '../core/utils/signature-types';

// ---------------------------------------------------------------------------
// ASN.1 navigation helpers
// ---------------------------------------------------------------------------

function asn1Child(node: forge.asn1.Asn1, index: number): forge.asn1.Asn1 | undefined {
	return Array.isArray(node.value) ? (node.value[index] as forge.asn1.Asn1 | undefined) : undefined;
}

function asn1Bytes(node: forge.asn1.Asn1): string {
	return typeof node.value === 'string' ? node.value : '';
}

// ---------------------------------------------------------------------------
// Internal: extract OCSP responder URLs from AIA extension
// ---------------------------------------------------------------------------

export function extractOcspUrls(certPem: string): string[] {
	try {
		const cert = new crypto.X509Certificate(certPem);
		const infoAccess = cert.infoAccess;
		if (!infoAccess) {
			return [];
		}
		const urls: string[] = [];
		for (const line of infoAccess.split('\n')) {
			const match = /OCSP\s*-\s*URI:(https?:\/\/\S+)/i.exec(line.trim());
			if (match?.[1]) {
				urls.push(match[1]);
			}
		}
		return urls;
	} catch {
		return [];
	}
}

// ---------------------------------------------------------------------------
// Internal: OCSP request / response
// ---------------------------------------------------------------------------

const SHA1_OID = '1.3.14.3.2.26';

/**
 * The OCSP request (RFC 6960) for the certificate `leafPem`, issued by `issuerPem`, with keys of
 * any algorithm; undefined when either is not a certificate.
 */
export function buildOcspRequestDer(leafPem: string, issuerPem: string): Buffer | undefined {
	try {
		const leaf = readCertificateIdBytes(new crypto.X509Certificate(leafPem).raw);
		const issuer = readCertificateIdBytes(new crypto.X509Certificate(issuerPem).raw);
		if (!leaf || !issuer) return undefined;
		const sha1 = (bytes: Uint8Array) => crypto.createHash('sha1').update(bytes).digest('latin1');
		const issuerNameHash = sha1(leaf.issuer);
		const issuerKeyHash = sha1(issuer.publicKey);
		const serialBytes = Buffer.from(leaf.serialNumber).toString('latin1');

		const request = forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
			forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
				forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
					forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
						forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
							forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.SEQUENCE, true, [
								forge.asn1.create(
									forge.asn1.Class.UNIVERSAL,
									forge.asn1.Type.OID,
									false,
									forge.asn1.oidToDer(SHA1_OID).getBytes(),
								),
								forge.asn1.create(forge.asn1.Class.UNIVERSAL, forge.asn1.Type.NULL, false, ''),
							]),
							forge.asn1.create(
								forge.asn1.Class.UNIVERSAL,
								forge.asn1.Type.OCTETSTRING,
								false,
								issuerNameHash,
							),
							forge.asn1.create(
								forge.asn1.Class.UNIVERSAL,
								forge.asn1.Type.OCTETSTRING,
								false,
								issuerKeyHash,
							),
							forge.asn1.create(
								forge.asn1.Class.UNIVERSAL,
								forge.asn1.Type.INTEGER,
								false,
								serialBytes,
							),
						]),
					]),
				]),
			]),
		]);

		return Buffer.from(forge.asn1.toDer(request).getBytes(), 'binary');
	} catch {
		return undefined;
	}
}

export function parseOcspResponseStatus(data: Buffer): CertificateRevocationStatus {
	try {
		const asn1 = forge.asn1.fromDer(forge.util.createBuffer(data.toString('binary')));
		const statusNode = asn1Child(asn1, 0);
		if (!statusNode || asn1Bytes(statusNode) !== '\x00') {
			return 'error';
		}

		const respBytesWrapper = asn1Child(asn1, 1);
		if (!respBytesWrapper) {
			return 'unknown';
		}
		const respBytesSeq = asn1Child(respBytesWrapper, 0);
		if (!respBytesSeq) {
			return 'unknown';
		}
		const respOctet = asn1Child(respBytesSeq, 1);
		if (!respOctet) {
			return 'unknown';
		}

		const basicResp = forge.asn1.fromDer(forge.util.createBuffer(asn1Bytes(respOctet)));
		const tbsData = asn1Child(basicResp, 0);
		if (!tbsData) {
			return 'unknown';
		}

		const first = asn1Child(tbsData, 0);
		const responsesIdx =
			first?.tagClass === forge.asn1.Class.CONTEXT_SPECIFIC && first.type === 0 ? 3 : 2;
		const responses = asn1Child(tbsData, responsesIdx);
		if (!responses) {
			return 'unknown';
		}

		const single = asn1Child(responses, 0);
		if (!single) {
			return 'unknown';
		}
		const certStatus = asn1Child(single, 1);
		if (!certStatus) {
			return 'unknown';
		}

		if (certStatus.tagClass === forge.asn1.Class.CONTEXT_SPECIFIC) {
			if (certStatus.type === 0) {
				return 'good';
			}
			if (certStatus.type === 1) {
				return 'revoked';
			}
		}
		return 'unknown';
	} catch {
		return 'error';
	}
}

// ---------------------------------------------------------------------------
// Public: certificate revocation check
// ---------------------------------------------------------------------------

/** Whether both certificates hold RSA keys: the ones inspection asks about unless told otherwise. */
export function hasRsaKeys(...pems: (string | undefined)[]): boolean {
	try {
		return pems.every(
			(pem) =>
				pem !== undefined && new crypto.X509Certificate(pem).publicKey.asymmetricKeyType === 'rsa',
		);
	} catch {
		return false;
	}
}

export async function evaluateCertificateRevocation(
	leafCertPem: string,
	issuerCertPem: string | undefined,
	options: OcspNetworkOptions = {},
): Promise<{
	status: CertificateRevocationStatus;
	error?: string;
	checkedOcspUrls: string[];
	checkedCrlUrls: string[];
}> {
	const ocspUrls = extractOcspUrls(leafCertPem);
	const checkedOcspUrls: string[] = [];
	const checkedCrlUrls: string[] = [];

	if (issuerCertPem && ocspUrls.length > 0) {
		const reqDer = buildOcspRequestDer(leafCertPem, issuerCertPem);
		if (reqDer) {
			for (const url of ocspUrls) {
				checkedOcspUrls.push(url);
				try {
					const resp = await httpPost(url, reqDer, 'application/ocsp-request', options);
					const status = parseOcspResponseStatus(resp);
					if (status === 'good' || status === 'revoked') {
						return { status, checkedOcspUrls, checkedCrlUrls };
					}
				} catch {
					/* continue to next responder */
				}
			}
		}
	}

	if (checkedOcspUrls.length === 0) {
		return { status: 'not-checked', checkedOcspUrls, checkedCrlUrls };
	}
	return {
		status: 'unknown',
		error: 'Could not determine revocation status from available responders.',
		checkedOcspUrls,
		checkedCrlUrls,
	};
}
