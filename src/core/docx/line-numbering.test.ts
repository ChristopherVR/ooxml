import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type DocumentModel } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const load = async (sectPr: string) => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>one</w:t></w:r></w:p>${sectPr}</w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
};
const xmlOf = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

describe('line numbering', () => {
	it('restarts on each page when there is no explicit restart mode', async () => {
		const { model } = await load('<w:sectPr><w:lnNumType w:countBy="1"/></w:sectPr>');
		expect(model.sections?.[0]?.lineNumberSettings?.restart).toBe('newPage');
	});

	it('numbers no line when w:countBy is missing or zero, as Word does', async () => {
		for (const element of [
			'<w:lnNumType/>',
			'<w:lnNumType w:distance="0"/>',
			'<w:lnNumType w:start="4" w:restart="continuous"/>',
			'<w:lnNumType w:countBy="0"/>',
		]) {
			const section = (await load(`<w:sectPr>${element}</w:sectPr>`)).model.sections![0]!;
			expect(section.lineNumbering).toBeUndefined();
			expect(section.lineNumberSettings).toBeUndefined();
		}
	});

	it('reads w:lnNumType values', async () => {
		const loaded = await load(
			'<w:sectPr><w:lnNumType w:countBy="5" w:start="3" w:distance="360" w:restart="newPage"/></w:sectPr>',
		);
		expect(loaded.model.sections![0]).toMatchObject({
			lineNumbering: true,
			lineNumberSettings: { countBy: 5, start: 4, restart: 'newPage', distanceTwips: 360 },
		});
	});

	it('writes, changes and removes line numbers', async () => {
		const loaded = await load('<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>');
		const edit = (change: (m: DocumentModel) => void) => {
			const model = structuredClone(loaded.model);
			change(model);
			return model;
		};
		const on = await xmlOf(
			await loaded.save(
				edit((m) => {
					m.sections![0]!.lineNumbering = true;
					m.sections![0]!.lineNumberSettings = { countBy: 1, start: 1, restart: 'newPage' };
				}),
			),
		);
		expect(on).toMatch(/<w:lnNumType [^>]*w:restart="newPage"/);
		expect(on).toMatch(/<w:lnNumType [^>]*w:countBy="1"/);
		expect(on.indexOf('lnNumType')).toBeGreaterThan(on.indexOf('pgSz'));

		const withLine = await load('<w:sectPr><w:lnNumType w:countBy="2"/></w:sectPr>');
		const removed = structuredClone(withLine.model);
		delete removed.sections![0]!.lineNumbering;
		delete removed.sections![0]!.lineNumberSettings;
		expect(await xmlOf(await withLine.save(removed))).not.toContain('lnNumType');
	});

	it('rejects a zero count before saving', async () => {
		const loaded = await load('<w:sectPr/>');
		const model = structuredClone(loaded.model);
		model.sections![0]!.lineNumberSettings = { countBy: 0, start: 1, restart: 'continuous' };
		await expect(loaded.save(model)).rejects.toThrow(/countBy/);
	});
	it('converts Word zero-based start values to visible numbers on parse and back on save', async () => {
		const loaded = await load('<w:sectPr><w:lnNumType w:countBy="1" w:start="2"/></w:sectPr>');
		expect(loaded.model.sections![0]!.lineNumberSettings!.start).toBe(3);
		const updated = structuredClone(loaded.model);
		updated.sections![0]!.lineNumberSettings!.start = 5;
		const xml = await xmlOf(await loaded.save(updated));
		expect(xml).toContain('w:start="4"');
		expect(
			(await loadDocx(await loaded.save(updated))).model.sections![0]!.lineNumberSettings!.start,
		).toBe(5);
	});
	it('preserves and explicitly disables paragraph suppression, including inherited values', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:suppressLineNumbers/></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const model = structuredClone(loaded.model);
		const paragraph = model.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('Expected paragraph');
		expect(paragraph.suppressLineNumbers).toBe(true);
		paragraph.suppressLineNumbers = false;
		expect(await xmlOf(await loaded.save(model))).toContain('<w:suppressLineNumbers w:val="0"');
		const reopened = await loadDocx(await loaded.save(model));
		expect(reopened.model.blocks[0]).toMatchObject({ suppressLineNumbers: false });
	});
});
