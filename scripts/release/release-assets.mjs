/**
 * The release assets shared by the two steps that put them on a GitHub release: the `sign-release`
 * job downloads and signs them (`scripts/release/sign-release-assets.mjs`, which runs cosign and holds no
 * write token), and the `attach-release-assets` job uploads them (`scripts/release/attach-release-assets.mjs`).
 */

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';

import { resolveTargets } from './publish-released.mjs';

/** The release tag of a target: `<npm-name>@<version>`. */
export const tagOf = (target) => `${target.npm}@${target.version}`;

/** The file `npm pack <name>@<version>` writes: `@scope/name` becomes `scope-name`. */
export const tarballName = (target) =>
	`${target.npm.replace(/^@/u, '').replace('/', '-')}-${target.version}.tgz`;

/** The sigstore bundle written next to a tarball. */
export const bundleName = (target) => `${tarballName(target)}.sigstore.json`;

/** The Subresource Integrity string npm records for a tarball. */
export const integrityOf = (bytes) =>
	`sha512-${createHash('sha512').update(bytes).digest('base64')}`;

const npmRegistry = 'https://registry.npmjs.org';

async function readRegistry(url, read, request, wait) {
	let failure;
	for (const delay of [0, 1000, 2000, 4000, 8000, 16000]) {
		if (delay > 0) await wait(delay);
		try {
			const response = await request(url, {
				redirect: 'error',
				signal: AbortSignal.timeout(20_000),
			});
			if (!response.ok) throw new Error(`HTTP ${response.status}`);
			return await read(response);
		} catch (error) {
			failure = error;
		}
	}
	throw new Error(`Unable to download ${url}: ${failure.message}`, { cause: failure });
}

/** Download a published version directly and check its bytes before signing. */
export async function downloadPublishedTarball(target, { request = fetch, wait = sleep } = {}) {
	// The version endpoint avoids npm pack's cached package index, which can lag behind publication.
	const metadata = `${npmRegistry}/${encodeURIComponent(target.npm)}/${encodeURIComponent(target.version)}`;
	const { name, version, dist } = await readRegistry(
		metadata,
		(response) => response.json(),
		request,
		wait,
	);
	if (name !== target.npm || version !== target.version || !dist?.tarball || !dist.integrity) {
		throw new Error(`Incomplete npm metadata for ${tagOf(target)}`);
	}
	const tarball = new URL(dist.tarball);
	if (tarball.origin !== npmRegistry) throw new Error(`Unexpected npm tarball URL: ${tarball}`);
	const bytes = await readRegistry(tarball, (response) => response.bytes(), request, wait);
	if (integrityOf(bytes) !== dist.integrity) {
		throw new Error(`Tarball integrity mismatch for ${tagOf(target)}`);
	}
	return bytes;
}

export const run = (command, args) =>
	spawnSync(command, args, {
		encoding: 'utf8',
		shell: process.platform === 'win32',
		stdio: ['ignore', 'pipe', 'pipe'],
	});

/** `--plan <file>` or `--tag <tag>`, `--dir <assets>` (default `$RUNNER_TEMP/release-assets`) and `--dry-run`. */
export function parseArgs(argv) {
	const options = { dryRun: false, dir: join(process.env.RUNNER_TEMP ?? '.', 'release-assets') };
	for (let index = 0; index < argv.length; index++) {
		const argument = argv[index];
		if (argument === '--dry-run') options.dryRun = true;
		else if (argument === '--plan') options.plan = argv[++index];
		else if (argument === '--tag') options.tag = argv[++index];
		else if (argument === '--dir') options.dir = argv[++index];
		else throw new Error(`Unknown argument '${argument}'.`);
	}
	if (!options.plan && !options.tag) throw new Error('Pass --plan <file> or --tag <tag>.');
	return options;
}

/** The packages the options name, from the release plan or the re-publish tag. */
export function targetsOf(options) {
	const plan = options.plan ? JSON.parse(readFileSync(options.plan, 'utf8')) : undefined;
	return resolveTargets({ plan, tag: options.tag });
}
