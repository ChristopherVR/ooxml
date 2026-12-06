import assert from 'node:assert/strict';
import { test } from 'node:test';

import {
	bundleName,
	downloadPublishedTarball,
	integrityOf,
	tagOf,
	tarballName,
} from './release-assets.mjs';

const scoped = { npm: '@christophervr/xlsx-core', version: '1.2.3' };
const plain = { npm: 'ooxml-core', version: '2.0.0' };

test('the release tag is <npm-name>@<version>', () => {
	assert.equal(tagOf(plain), 'ooxml-core@2.0.0');
	assert.equal(tagOf(scoped), '@christophervr/xlsx-core@1.2.3');
});

test('tarball names follow npm pack, flattening a scope', () => {
	assert.equal(tarballName(plain), 'ooxml-core-2.0.0.tgz');
	assert.equal(tarballName(scoped), 'christophervr-xlsx-core-1.2.3.tgz');
});

test('the bundle sits next to the tarball with a .sigstore.json suffix', () => {
	assert.equal(bundleName(plain), 'ooxml-core-2.0.0.tgz.sigstore.json');
});

test('a tarball is compared with the integrity string npm records', () => {
	// `echo -n abc | openssl dgst -sha512 -binary | base64`
	assert.equal(
		integrityOf(Buffer.from('abc')),
		'sha512-3a81oZNherrMQXNJriBBMRLm+k6JqX6iCp7u5ktV05ohkpkqJ0/BqDa6PCOj/uu9RU1EI2Q86A4qmslPpUyknw==',
	);
});

test('signing retries a fresh package version and tarball until the registry serves them', async () => {
	const bytes = Buffer.from('published tarball');
	const versionUrl = 'https://registry.npmjs.org/%40christophervr%2Fxlsx-core/1.2.3';
	const tarball = 'https://registry.npmjs.org/@christophervr/xlsx-core/-/xlsx-core-1.2.3.tgz';
	const responses = [
		new Response(null, { status: 404 }),
		Response.json({
			name: scoped.npm,
			version: scoped.version,
			dist: { tarball, integrity: integrityOf(bytes) },
		}),
		new Response(null, { status: 503 }),
		new Response(bytes),
	];
	const urls = [];
	const result = await downloadPublishedTarball(scoped, {
		request: async (url) => {
			urls.push(String(url));
			return responses.shift();
		},
		wait: async () => {},
	});
	assert.deepEqual(urls, [versionUrl, versionUrl, tarball, tarball]);
	assert.deepEqual(Buffer.from(result), bytes);
});

test('signing refuses tarball bytes that differ from published integrity', async () => {
	const tarball = 'https://registry.npmjs.org/ooxml-core/-/ooxml-core-2.0.0.tgz';
	const responses = [
		Response.json({
			name: plain.npm,
			version: plain.version,
			dist: { tarball, integrity: integrityOf(Buffer.from('published tarball')) },
		}),
		new Response('different tarball'),
	];
	await assert.rejects(
		downloadPublishedTarball(plain, { request: async () => responses.shift() }),
		/Tarball integrity mismatch for ooxml-core@2.0.0/u,
	);
});
