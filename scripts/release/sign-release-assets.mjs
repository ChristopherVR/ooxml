#!/usr/bin/env node
/**
 * Signs every published package's tarball with a keyless sigstore bundle, for its GitHub release
 * (OpenSSF Scorecard "Signed-Releases"). `scripts/release/attach-release-assets.mjs` uploads them.
 *
 * Usage:
 *   node scripts/release/sign-release-assets.mjs --plan release-plan.json [--dir <assets>]
 *   node scripts/release/sign-release-assets.mjs --tag <npm-name>@<semver> [--dir <assets>]
 *   --dry-run   print what would be downloaded and signed
 *
 * The tarball is fetched from the exact version on the npm registry and checked against its
 * published integrity. Signing is keyless: `cosign sign-blob` uses the job's
 * GitHub OIDC identity (`id-token: write`), and the bundle records the workflow that signed.
 * cosign is third-party code, so this step gets no token; the attach step skips a package whose
 * GitHub release does not exist.
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
	bundleName,
	downloadPublishedTarball,
	parseArgs,
	run,
	tagOf,
	tarballName,
	targetsOf,
} from './release-assets.mjs';

async function signTarget(target, directory, dryRun) {
	const tag = tagOf(target);
	const tarball = join(directory, tarballName(target));
	const bundle = join(directory, bundleName(target));
	if (dryRun) {
		console.log(`[dry-run] download ${tag}, sign ${tarball} into ${bundle}`);
		return;
	}
	writeFileSync(tarball, await downloadPublishedTarball(target));
	const result = run('cosign', ['sign-blob', '--yes', '--bundle', bundle, tarball]);
	if (result.status !== 0) {
		throw new Error(`'cosign sign-blob' failed: ${result.error ?? result.stderr}`);
	}
	console.log(`Signed ${tag}: ${tarballName(target)} and ${bundleName(target)}`);
}

async function main() {
	const options = parseArgs(process.argv.slice(2));
	mkdirSync(options.dir, { recursive: true });
	const failed = [];
	for (const target of targetsOf(options)) {
		try {
			await signTarget(target, options.dir, options.dryRun);
		} catch (error) {
			console.error(`::error::${tagOf(target)}: ${error.message}`);
			failed.push(target);
		}
	}
	if (failed.length > 0) {
		console.error(`Failed to sign: ${failed.map(tagOf).join(', ')}`);
		process.exit(1);
	}
}

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) await main();
