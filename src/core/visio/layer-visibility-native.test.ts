import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { checkVisioAlternativeText } from './accessibility';
import { resolveVisioPageVisibility } from './visibility';
import type { VisioShape } from './model';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, row, section, shape } from './test-fixtures';
import { indexDocumentText } from './ui/document-text-search';
import { hasVisibleShapeContent } from './ui/selection';
import { collectVisioWebfontRuns } from './webfont-runs';
import native from './__fixtures__/layer-visibility-native.json';

/** The group parts the recording probes, in the order the group holds them. */
const PARTS: Readonly<Record<string, readonly string[]>> = {
	nested: ['/nested', '/hidden'],
	'nested/nested': ['/visible', '/unlayered'],
};

it('shows and hides the shapes, groups and members Visio does', async () => {
	const url = new URL('./__fixtures__/layer-visibility-native.vsdx', import.meta.url);
	const page = (await parseVsdx(new Uint8Array(readFileSync(url)))).pages[0]!;
	const hidden = new Map(
		resolveVisioPageVisibility(page).map((entry) => [entry.shape, entry.hidden]),
	);
	const shown: Record<string, boolean> = {};
	const read = (item: VisioShape, name: string) => {
		const group = item.children.length > 0;
		shown[group ? `${name}/own` : name] = !hidden.get(item);
		const parts = PARTS[name] ?? ['/first', '/second'];
		item.children.forEach((child, index) =>
			read(child, `${name === 'nested/nested' ? 'nested' : name}${parts[index]}`),
		);
	};
	for (const item of page.shapes) read(item, item.nameU!);
	for (const [name, painted] of Object.entries(native.painted))
		// Visio leaves these out of an export only; on screen they show, as they do here.
		expect([name, shown[name]]).toEqual([
			name,
			painted || name === 'non-printing' || name === 'non-printing-shape',
		]);
	// The frame around the page has no name and was left out of the recording.
	const selected = page.shapes.filter((item) => !hidden.get(item) && item.nameU);
	expect(selected.map((item) => item.nameU).sort()).toEqual([...native.selectAll].sort());
});

it('keeps search, accessibility checks and fonts to what shows', async () => {
	const text = (value: string) => `<Text>${value}</Text>`;
	const member = (id: string, layers: string, value: string) =>
		shape(id, cell('LayerMember', layers) + rectangle + text(value));
	const document = await parseVsdx(
		await fixture({
			pages: [
				{
					id: '0',
					pageCells: section(
						'Layer',
						row(0, '', cell('Visible', 0)) + row(1, '', cell('Visible', 1)),
					),
					contents: `<Shapes>${shape(
						'1',
						cell('LayerMember', '0') +
							rectangle +
							text('group') +
							`<Shapes>${member('2', '1', 'shown')}${member('3', '0', 'hidden')}${member('4', '0;1', 'both')}${shape('5', rectangle)}</Shapes>`,
						'Type="Group"',
					)}</Shapes>`,
				},
			],
		}),
	);
	const group = document.pages[0]!.shapes[0]!;
	expect(group.hidden).toBe(true);
	expect(hasVisibleShapeContent(group, undefined)).toBe(true);
	expect(indexDocumentText(document).entries.map((entry) => entry.result.preview)).toEqual([
		'shown',
		'both',
	]);
	expect(checkVisioAlternativeText(document).map((issue) => issue.shapeId)).toEqual(['5']);
	const used = collectVisioWebfontRuns(document)
		.map((run) => run.text)
		.join('');
	expect([...used].sort().join('')).toBe([...new Set('shownboth')].sort().join(''));
	// A group hidden for another reason takes its members with it.
	group.visibility!.noShow = true;
	expect(hasVisibleShapeContent(group, undefined)).toBe(false);
	expect(indexDocumentText(document).entries).toEqual([]);
	expect(checkVisioAlternativeText(document)).toEqual([]);
	expect(collectVisioWebfontRuns(document)).toEqual([]);
});
