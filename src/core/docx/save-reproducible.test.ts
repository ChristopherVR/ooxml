/**
 * `saveDocx` with an injected `now` and a seeded id source gives the same bytes whenever it runs:
 * ZIP entries are dated 1980-01-01 (as Word writes) and the ids Word draws at random (here the
 * bibliography data store item) come from the source. A new document names no face in its
 * styles; they refer to the theme fonts, which its theme part names.
 */
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { OFFICE_THEME_FONTS } from '../drawingml/office-theme-fonts';
import { seededIdSource } from '../opc/reproducible';
import { DEFAULT_STYLES_XML } from './default-styles';
import { createDocument, type DocumentModel } from './model';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { bodySplicing } from './save-splice';

const NOW = new Date('2026-01-15T09:00:00Z');
const SOURCES =
	'<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="" StyleName=""/>';

function model(): DocumentModel {
	const doc = createDocument();
	doc.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Hello' }] }];
	doc.packageInformation = { bibliography: { xml: SOURCES } };
	return doc;
}

const save = () => saveDocx(model(), undefined, { now: NOW, ids: seededIdSource(7) });

afterEach(() => {
	vi.useRealTimers();
});

describe('reproducible Word saves', () => {
	it.each([false, true])(
		'keeps saves independent and preserves markup (fallback %s)',
		async (fallback) => {
			const part = 'word/document.xml';
			const extension = fallback ? '<?test fallback?><x:keep/>' : '<x:keep/>';
			const declaration = '<?xml version="1.0"?>\r\n';
			const zip = await JSZip.loadAsync(await save());
			const xml = await zip.file(part)?.async('string');
			const source =
				declaration + xml?.replace('<w:body>', '<w:body xmlns:x="urn:test">' + extension);
			zip.file(part, source);
			const original = await zip.generateAsync({ type: 'uint8array' });
			const parser = vi.spyOn(DOMParser.prototype, 'parseFromString');
			try {
				const loaded = await loadDocx(original);
				const sourceParses = () => parser.mock.calls.filter(([xml]) => xml === source).length;
				const edit = (text: string) => ({
					...loaded.model,
					blocks: [
						{ type: 'paragraph' as const, id: loaded.model.blocks[0]!.id, runs: [{ text }] },
					],
				});
				const saveEdit = (text: string) => loaded.save(edit(text), undefined, { now: NOW });
				expect(await loaded.save()).toEqual(original);
				// The read-only parser avoids allocating the editable tree until a changed save.
				expect(sourceParses()).toBe(fallback ? 1 : 0);
				const [first, second] = await Promise.all([saveEdit('First'), saveEdit('Second')]);
				// A source the lightweight parser reads is spliced, never parsed whole.
				expect(sourceParses()).toBe(fallback ? 2 : 0);
				for (const [bytes, text] of [
					[first, 'First'],
					[second, 'Second'],
				] as const) {
					const saved = await (await JSZip.loadAsync(bytes)).file(part)?.async('string');
					expect(saved?.startsWith(declaration)).toBe(true);
					expect(saved).toContain(extension);
					expect(saved).toContain(`<w:t>${text}</w:t>`);
				}
				expect(await saveEdit('First')).toEqual(first);
				expect(sourceParses()).toBe(fallback ? 2 : 0);
			} finally {
				parser.mockRestore();
			}
		},
	);

	it('gives identical bytes for the same now and seed at different times', async () => {
		vi.useFakeTimers({ toFake: ['Date'] });
		vi.setSystemTime(new Date('2026-05-05T10:00:00Z'));
		const first = await save();
		vi.setSystemTime(new Date('2026-06-07T11:00:03Z'));
		const second = await save();
		expect(Buffer.from(second).equals(Buffer.from(first))).toBe(true);
		const view = new DataView(first.buffer, first.byteOffset);
		expect(view.getUint16(12, true)).toBe(0x21);
	});

	it.each([true, false])(
		'reuses a plain text body without carrying a reverted paragraph into a later save (splicing %s)',
		async (splicing) => {
			bodySplicing.enabled = splicing;
			const original = model();
			original.blocks.push({ type: 'paragraph', id: 'p2', runs: [{ text: 'Control' }] });
			const bytes = await saveDocx(original, undefined, { now: NOW });
			const initial = await loadDocx(bytes);
			const modelWith = (text: string, other = 'Control'): DocumentModel => ({
				...initial.model,
				blocks: [text, other].map((value, index) => ({
					type: 'paragraph',
					id: initial.model.blocks[index]!.id,
					runs: [{ text: value }],
				})),
			});
			const part = 'word/document.xml';
			const source = await (await JSZip.loadAsync(bytes)).file(part)?.async('string');
			const parser = vi.spyOn(DOMParser.prototype, 'parseFromString');
			try {
				await initial.save(modelWith('First'), undefined, { now: NOW });
				const second = await initial.save(modelWith('Second'), undefined, { now: NOW });
				expect(parser.mock.calls.filter(([xml]) => source === xml)).toHaveLength(splicing ? 0 : 1);
				const cold = await loadDocx(bytes);
				expect(second).toEqual(await cold.save(modelWith('Second'), undefined, { now: NOW }));
				const reverted = await initial.save(modelWith('Hello', 'Other edit'), undefined, {
					now: NOW,
				});
				const expected = await cold.save(modelWith('Hello', 'Other edit'), undefined, { now: NOW });
				expect(reverted).toEqual(expected);
				expect((await loadDocx(reverted)).model.blocks[0]).toMatchObject({
					runs: [{ text: 'Hello' }],
				});
				expect(await initial.save()).toEqual(bytes);
				const reloaded = await loadDocx(second);
				expect(reloaded.model.blocks[0]).toMatchObject({ runs: [{ text: 'Second' }] });
			} finally {
				parser.mockRestore();
				bodySplicing.enabled = true;
			}
		},
	);

	it('draws the data store item id from the source, at random by default', async () => {
		const itemId = async (bytes: Uint8Array) => {
			const zip = await JSZip.loadAsync(bytes);
			const name = Object.keys(zip.files).find((part) =>
				/^customXml\/itemProps\d+\.xml$/u.test(part),
			);
			const xml = await zip.file(name!)!.async('string');
			return /ds:itemID="([^"]+)"/u.exec(xml)?.[1];
		};
		expect(await itemId(await save())).toBe(await itemId(await save()));
		const random = await itemId(await saveDocx(model()));
		expect(random).toMatch(/^\{[0-9A-F-]{36}\}$/u);
		expect(random).not.toBe(await itemId(await saveDocx(model())));
	});

	it('refers new styles to the theme fonts and saves the default theme', async () => {
		// Only w:rFonts names fonts; w:lang also has a w:eastAsia attribute (a language).
		expect(DEFAULT_STYLES_XML).not.toMatch(/<w:rFonts[^>]*\sw:(?:ascii|hAnsi|eastAsia|cs)="/u);
		expect(DEFAULT_STYLES_XML).toContain('w:asciiTheme="minorHAnsi"');
		expect(DEFAULT_STYLES_XML).toContain('w:asciiTheme="majorHAnsi"');
		const zip = await JSZip.loadAsync(await save());
		const theme = await zip.file('word/theme/theme1.xml')?.async('string');
		expect(theme).toContain(`<a:latin typeface="${OFFICE_THEME_FONTS.major}"`);
		expect(theme).toContain(`<a:latin typeface="${OFFICE_THEME_FONTS.minor}"`);
	});
});
