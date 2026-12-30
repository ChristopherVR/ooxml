/**
 * The short product overview belongs to the viewer guide. Keep the framework-specific
 * install, API, demos and privacy notes in each package's own README.
 */
import { readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { PACKAGES } from '../release/release-plan.mjs';

const root = fileURLToPath(new URL('../..', import.meta.url));
const read = (file) => readFileSync(resolve(root, file), 'utf8').replaceAll('\r\n', '\n');
const region = /<!-- product-overview -->[\s\S]*?<!-- \/product-overview -->/gu;

function overview(path, text = read(path)) {
	const matches = text.match(region);
	if (matches?.length !== 1) throw new Error(`Expected one product overview in ${path}`);
	return matches[0];
}

export function checkPackageReadmes(write = false) {
	const errors = [];
	for (const { dir, npm } of Object.values(PACKAGES)) {
		const pkg = JSON.parse(read(`${dir}/package.json`));
		const path = `${dir}/README.md`;
		let text = read(path);
		if (pkg.name !== npm || !pkg.description?.trim() || !text.includes(`# ${npm}\n`))
			errors.push(`${path} needs the published package name and a manifest description`);
		const binding = /^(viewers\/[^/]+)\/packages\/(react|vue|angular|svelte|solid|vanilla)$/u.exec(
			dir,
		);
		if (binding) {
			const source = `${binding[1]}/README.md`;
			const section = overview(source);
			if (overview(path, text) !== section) {
				if (write) {
					text = text.replace(region, () => section);
					writeFileSync(resolve(root, path), text);
				} else errors.push(`${path} has drifted from ${source}. Run bun run docs:sync-packages`);
			}
		}
		// A longer README can be cut off on the registry even when the tarball is intact.
		if (Buffer.byteLength(text) > 65_536)
			errors.push(`${path} exceeds 64 KiB. Move long reference material into the documentation`);
	}
	return errors;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
	const errors = checkPackageReadmes(process.argv.includes('--write'));
	if (errors.length) {
		console.error(errors.join('\n'));
		process.exitCode = 1;
	} else console.log(`Checked ${Object.keys(PACKAGES).length} package READMEs.`);
}
