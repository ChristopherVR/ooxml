import { readFileSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import {
	OFFICE_UI_TAGS,
	defineOfficeAddInsDialog,
	defineOfficeCloudDialog,
	defineOfficeProofingDialog,
	defineOfficeRibbonCustomizer,
	defineOfficeSaveConflict,
	registerOfficeUi,
} from './index';
import { buildManifest, LAZY_TAGS } from './manifest';
import { registerVbaElements } from './vba/index';

const FILE = resolve(process.cwd(), 'custom-elements.json');

let manifest: ReturnType<typeof buildManifest>;
beforeAll(async () => {
	registerOfficeUi();
	await defineOfficeAddInsDialog();
	await defineOfficeCloudDialog();
	await defineOfficeProofingDialog();
	await defineOfficeRibbonCustomizer();
	await defineOfficeSaveConflict();
	registerVbaElements();
	manifest = buildManifest();
});

describe('custom-elements.json', () => {
	it('lists every element once, with its attributes, properties and events', () => {
		const tags = manifest.modules.flatMap((module) =>
			module.declarations.map((declaration) => declaration.tagName),
		);
		expect(tags.sort()).toEqual([...OFFICE_UI_TAGS, ...LAZY_TAGS].sort());
		const button = manifest.modules
			.flatMap((module) => module.declarations)
			.find((declaration) => declaration.tagName === 'office-ui-button')!;
		expect(button.attributes.map((attribute) => attribute.name)).toContain('label');
		expect(button.members.map((member) => member.name)).toContain('disabled');
		expect(button.events.map((event) => event.name)).toContain('office-command');
		expect(button.description).toContain('Command button');
	});

	it('documents the select reapply opt-in as an attribute without losing its class description', () => {
		const select = manifest.modules
			.flatMap((module) => module.declarations)
			.find((declaration) => declaration.tagName === 'office-ui-select')!;
		expect(select.attributes.map((attribute) => attribute.name)).toContain('commit-on-reselect');
		expect(select.attributes.find((attribute) => attribute.name === 'commit-on-reselect')).toEqual({
			name: 'commit-on-reselect',
		});
		expect(select.description).toContain('Single-select combobox');
		expect(select.description).toContain('The presence of `commit-on-reselect`');
		expect(select.description).toContain('Omitted: change-only select');
	});

	// Run `bun run gen:manifest` after changing an element; the file ships with the package.
	it('is up to date', () => {
		const next = `${JSON.stringify(manifest, null, '\t')}\n`;
		if (process.env.UPDATE_MANIFEST) writeFileSync(FILE, next);
		expect(readFileSync(FILE, 'utf8').replaceAll('\r\n', '\n')).toBe(next);
	});
});
