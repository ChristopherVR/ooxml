import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import { saveDocx } from './save';
import { createDocument } from './index';
import { listRevisions, rejectAllRevisions, rejectRevision } from './revision-commands';
import type { DocumentModel, Revision, SectionProperties } from './model';

// The snapshot a tracked page setup change writes (`w:sectPrChange`) holds the whole `w:pgSz` and `w:pgMar` the
// section had before, so rejecting it, in Word or here, restores the page it came from. The document writer puts the
// model's page on the final section before the sections are written, so a clone of that section already carries the
// new geometry.

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** A minimal package whose body is `body`. */
async function packageWithBody(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${RELS}"></Relationships>`);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/**
 * A package written the way Word writes tracked page setup changes: a section break whose left margin changed
 * and a final section turned landscape. Each `w:sectPrChange` holds the page the section had before.
 */
function propertyRevisionFixture(): Promise<Uint8Array> {
	const who = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"';
	const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
	const margins = (left: number) =>
		`<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/>`;
	const portrait = '<w:pgSz w:w="12240" w:h="15840"/>';
	return packageWithBody(
		`<w:p><w:pPr><w:sectPr>${portrait}${margins(720)}<w:sectPrChange w:id="104" ${who}><w:sectPr>${portrait}${margins(1440)}</w:sectPr></w:sectPrChange></w:sectPr></w:pPr>${run('Intro')}</w:p>` +
			`<w:p>${run('Outro')}</w:p>` +
			`<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>${margins(1440)}<w:sectPrChange w:id="105" ${who}><w:sectPr>${portrait}${margins(1440)}</w:sectPr></w:sectPrChange></w:sectPr>`,
	);
}

const PORTRAIT = { width: 12240, height: 15840 };
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const changeOf = (xml: string) =>
	/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/.exec(xml)?.[0] ?? '';
/** The change element's snapshot, then the live section without it. */
const split = (xml: string) => {
	const change = changeOf(xml);
	return { change, live: xml.replace(change, '') };
};
const tag = (xml: string, name: string) => new RegExp(`<w:${name}\\b[^>]*>`).exec(xml)?.[0] ?? '';

/** A loaded portrait Letter document: the section as the file holds it is the writer's base. */
const portrait = async () => loadDocx(await saveDocx(createDocument()));

/**
 * The model as the editor leaves it after a tracked page setup change: the section holds the new
 * fields, the model's page follows them in pixels, and the revision records `previous`.
 */
function changed(
	model: DocumentModel,
	fields: Partial<SectionProperties>,
	previous: Record<string, unknown>,
): DocumentModel {
	const section = model.sections!.at(-1)!;
	const next: SectionProperties = {
		...section,
		...fields,
		formatRevision: {
			id: '900',
			kind: 'sectionChange',
			author: 'Ada',
			date: '2026-12-20T00:00:00Z',
			previousProperties: previous,
		} as Revision,
	};
	const page = {
		width: next.pageWidthTwips / 15,
		height: next.pageHeightTwips / 15,
		marginTop: next.marginTopTwips / 15,
		marginRight: next.marginRightTwips / 15,
		marginBottom: next.marginBottomTwips / 15,
		marginLeft: next.marginLeftTwips / 15,
	};
	return { ...model, page, sections: [...model.sections!.slice(0, -1), next] };
}

const LANDSCAPE = {
	orientation: 'landscape',
	pageWidthTwips: PORTRAIT.height,
	pageHeightTwips: PORTRAIT.width,
} as Partial<SectionProperties>;

describe('the snapshot of a tracked page setup change', () => {
	it('holds the portrait page of an orientation change, without w:orient', async () => {
		const loaded = await portrait();
		const model = changed(loaded.model, LANDSCAPE, {
			pageWidthTwips: PORTRAIT.width,
			pageHeightTwips: PORTRAIT.height,
			orientation: 'portrait',
		});
		const { change, live } = split(await documentXml(await loaded.save(model)));
		const previous = tag(change, 'pgSz');
		expect(previous).toContain(`w:w="${PORTRAIT.width}"`);
		expect(previous).toContain(`w:h="${PORTRAIT.height}"`);
		expect(previous).not.toContain('w:orient');
		expect(tag(live, 'pgSz')).toMatch(/w:w="15840"[^>]*w:h="12240"[^>]*w:orient="landscape"/);
	});

	it('holds the portrait page when only the orientation was recorded', async () => {
		const loaded = await portrait();
		const model = changed(loaded.model, LANDSCAPE, { orientation: 'portrait' });
		const { change } = split(await documentXml(await loaded.save(model)));
		const previous = tag(change, 'pgSz');
		expect(previous).toContain(`w:w="${PORTRAIT.width}"`);
		expect(previous).toContain(`w:h="${PORTRAIT.height}"`);
		expect(previous).not.toContain('w:orient');
	});

	it('holds the whole prior page of a size change alone', async () => {
		const loaded = await portrait();
		const model = changed(
			loaded.model,
			{ pageWidthTwips: 11906, pageHeightTwips: 16838 } as Partial<SectionProperties>,
			{ pageWidthTwips: PORTRAIT.width, pageHeightTwips: PORTRAIT.height },
		);
		const { change, live } = split(await documentXml(await loaded.save(model)));
		const previous = tag(change, 'pgSz');
		expect(previous).toContain(`w:w="${PORTRAIT.width}"`);
		expect(previous).toContain(`w:h="${PORTRAIT.height}"`);
		expect(tag(change, 'pgMar')).toBe('');
		expect(tag(live, 'pgSz')).toContain('w:w="11906"');
	});

	it('holds the whole prior w:pgMar of a margin change', async () => {
		const loaded = await portrait();
		const model = changed(
			loaded.model,
			{ marginTopTwips: 2880, marginLeftTwips: 720 } as Partial<SectionProperties>,
			{ marginTopTwips: 1440, marginLeftTwips: 1440 },
		);
		const { change, live } = split(await documentXml(await loaded.save(model)));
		const previous = tag(change, 'pgMar');
		for (const [name, value] of Object.entries({
			top: 1440,
			right: 1440,
			bottom: 1440,
			left: 1440,
			header: 720,
			footer: 720,
			gutter: 0,
		}))
			expect(previous, name).toContain(`w:${name}="${value}"`);
		expect(tag(change, 'pgSz')).toBe('');
		expect(tag(live, 'pgMar')).toContain('w:top="2880"');
	});

	it('rejects back to the portrait page, in the model and in the saved file', async () => {
		const loaded = await portrait();
		const model = changed(loaded.model, LANDSCAPE, {
			pageWidthTwips: PORTRAIT.width,
			pageHeightTwips: PORTRAIT.height,
			orientation: 'portrait',
		});
		const reopened = await loadDocx(await loaded.save(model));
		const [entry] = listRevisions(reopened.model);
		expect(entry?.kind).toBe('sectionChange');
		for (const rejected of [
			rejectRevision(reopened.model, entry!.id),
			rejectAllRevisions(reopened.model),
		]) {
			expect(rejected.sections!.at(-1)).toMatchObject({
				orientation: 'portrait',
				pageWidthTwips: PORTRAIT.width,
				pageHeightTwips: PORTRAIT.height,
			});
			const saved = await documentXml(await reopened.save(rejected));
			expect(saved).not.toContain('sectPrChange');
			const size = tag(saved, 'pgSz');
			expect(size).toContain(`w:w="${PORTRAIT.width}"`);
			expect(size).toContain(`w:h="${PORTRAIT.height}"`);
			expect(size).not.toContain('w:orient');
		}
	});

	it('writes a section break the same way as the final section', async () => {
		const bytes = await packageWithBody(
			`<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`,
		);
		const loaded = await loadDocx(bytes);
		const first = loaded.model.sections![0]!;
		const edited: DocumentModel = {
			...loaded.model,
			sections: [
				{
					...first,
					...LANDSCAPE,
					formatRevision: {
						id: '901',
						kind: 'sectionChange',
						author: 'Ada',
						previousProperties: { orientation: 'portrait' },
					} as Revision,
				},
				...loaded.model.sections!.slice(1),
			],
		};
		const xml = await documentXml(await loaded.save(edited));
		const previous = tag(changeOf(xml), 'pgSz');
		expect(previous).toContain('w:w="12240"');
		expect(previous).toContain('w:h="15840"');
		expect(previous).not.toContain('w:orient');
	});
});

describe('the snapshot of a tracked page setup change that came with a file', () => {
	it('keeps a Word-written page size and margins exactly through a save', async () => {
		const bytes = await propertyRevisionFixture();
		const before = await documentXml(bytes);
		const loaded = await loadDocx(bytes);
		const after = await documentXml(await loaded.save(loaded.model));
		const snapshots = (xml: string) =>
			[...xml.matchAll(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g)].map(([item]) =>
				item.replace(/ w:(date|rsid\w*)="[^"]*"/g, ''),
			);
		expect(snapshots(after)).toEqual(snapshots(before));
		expect(snapshots(after)).toHaveLength(2);
		// The final section is landscape now; its snapshot still says portrait, with no orient.
		expect(tag(snapshots(after)[1]!, 'pgSz')).not.toContain('w:orient');
	});

	it('keeps the margins of a document Word saved with a tracked margin change', async () => {
		const bytes = new Uint8Array(
			await readFile(resolve(__dirname, '__fixtures__/property-revisions/section-margins.docx')),
		);
		const loaded = await loadDocx(bytes);
		const snapshot = (xml: string) => changeOf(xml).replace(/ w:(date|rsid\w*)="[^"]*"/g, '');
		const before = snapshot(await documentXml(bytes));
		expect(before).toContain('<w:pgMar');
		expect(snapshot(await documentXml(await loaded.save(loaded.model)))).toBe(before);
	});
});
