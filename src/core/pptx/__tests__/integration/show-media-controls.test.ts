import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';

const PART = 'ppt/presProps.xml';
const POWERPOINT_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const MEDIA_URI = '{2FDB2607-1784-4EEB-B798-7EB5836EED8A}';
const LASER =
	'<p:ext uri="{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}">' +
	`<p14:laserClr xmlns:p14="${POWERPOINT_NS}"><a:srgbClr val="FF0000"/></p14:laserClr></p:ext>`;

function properties(extension = ''): string {
	return (
		'<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
		'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
		`<p:showPr><p:present/><p:sldAll/><p:extLst>${LASER}${extension}</p:extLst></p:showPr>` +
		'</p:presentationPr>'
	);
}

async function loadDeck(xml: string, slideCount = 1) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	for (let index = 0; index < slideCount; index++) data.slides.push(createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	handler.dispose();
	zip.file(PART, xml);
	const reader = new PptxHandler();
	const loaded = await reader.load(await zip.generateAsync({ type: 'arraybuffer' }));
	return { reader, loaded };
}

describe('Show Media Controls presentation setting', () => {
	it.each([
		['0', false],
		['false', false],
		['1', true],
		['true', true],
	] as const)(
		'reads native value %s and allows switching it without losing the laser setting',
		async (lexical, enabled) => {
			const extension = `<p:ext uri="${MEDIA_URI}"><custom:showMediaCtrls xmlns:custom="${POWERPOINT_NS}" val="${lexical}"/></p:ext>`;
			const { reader, loaded } = await loadDeck(properties(extension));
			expect(loaded.presentationProperties?.showMediaControls).toBe(enabled);
			const bytes = await reader.save(loaded.slides, {
				presentationProperties: { ...loaded.presentationProperties, showMediaControls: !enabled },
			});
			const xml = await (await JSZip.loadAsync(bytes)).file(PART)?.async('string');
			expect(xml).toMatch(
				/<p14:laserClr[^>]*><a:srgbClr val="FF0000"(?:\/>|><\/a:srgbClr>)<\/p14:laserClr>/u,
			);
			expect(xml?.match(/2FDB2607/gu)).toHaveLength(1);
			expect(xml).toContain(
				`<custom:showMediaCtrls xmlns:custom="${POWERPOINT_NS}" val="${enabled ? '0' : '1'}"`,
			);
			const reopened = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
			expect(reopened.presentationProperties?.showMediaControls).toBe(!enabled);
		},
	);

	it('leaves an absent setting absent, but can author an explicit value', async () => {
		const { reader, loaded } = await loadDeck(properties());
		expect(loaded.presentationProperties?.showMediaControls).toBeUndefined();
		const unchanged = await reader.save(loaded.slides, {
			presentationProperties: loaded.presentationProperties,
		});
		expect(await (await JSZip.loadAsync(unchanged)).file(PART)?.async('string')).not.toContain(
			MEDIA_URI,
		);

		const authored = await reader.save(loaded.slides, {
			presentationProperties: { showMediaControls: false },
		});
		const xml = await (await JSZip.loadAsync(authored)).file(PART)?.async('string');
		expect(xml).toMatch(
			/<p14:laserClr[^>]*><a:srgbClr val="FF0000"(?:\/>|><\/a:srgbClr>)<\/p14:laserClr>/u,
		);
		expect(xml).toContain(
			`<p:ext uri="${MEDIA_URI}"><p14:showMediaCtrls xmlns:p14="${POWERPOINT_NS}" val="0"`,
		);
	});
	it('writes the correct show part when source properties have no show node', async () => {
		const xml =
			'<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" />';
		const { reader, loaded } = await loadDeck(xml);
		const bytes = await reader.save(loaded.slides, {
			presentationProperties: { showMediaControls: true },
		});
		const savedXml = await (await JSZip.loadAsync(bytes)).file(PART)?.async('string');
		expect(savedXml).toMatch(/<p:showPr><p:present>.*<p:extLst>.*<p14:showMediaCtrls[^>]+val="1"/u);
		const reopened = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
		expect(reopened.presentationProperties?.showMediaControls).toBe(true);
	});
});

describe('laser pointer color', () => {
	it('edits the native color independently of the pen and media control settings', async () => {
		const media = `<p:ext uri="${MEDIA_URI}"><p14:showMediaCtrls xmlns:p14="${POWERPOINT_NS}" val="0"/></p:ext>`;
		const { reader, loaded } = await loadDeck(
			properties(media).replace(
				'<p:sldAll/>',
				'<p:sldAll/><p:penClr><a:srgbClr val="001122"/></p:penClr>',
			),
		);
		expect(loaded.presentationProperties?.laserPointerColor).toMatch(/^#ff0000$/iu);
		const bytes = await reader.save(loaded.slides, {
			presentationProperties: { ...loaded.presentationProperties, laserPointerColor: '#00ff00' },
		});
		const reopened = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
		expect(reopened.presentationProperties?.laserPointerColor).toMatch(/^#00ff00$/iu);
		expect(reopened.presentationProperties?.penColor).toMatch(/^#001122$/iu);
		expect(reopened.presentationProperties?.showMediaControls).toBe(false);
	});
	it('preserves an untouched color choice and can author a color without a show properties node', async () => {
		const { reader, loaded } = await loadDeck(
			properties().replace('<a:srgbClr val="FF0000"/>', '<a:prstClr val="blue"/>'),
		);
		expect(loaded.presentationProperties?.laserPointerColor).toMatch(/^#0000ff$/iu);
		const unchanged = await reader.save(loaded.slides, {
			presentationProperties: loaded.presentationProperties,
		});
		const xml = await (await JSZip.loadAsync(unchanged)).file(PART)?.async('string');
		expect(xml).toMatch(/<p14:laserClr[^>]*><a:prstClr val="blue"/u);

		const empty = await loadDeck(
			'<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" />',
		);
		expect(empty.loaded.presentationProperties?.laserPointerColor).toBeUndefined();
		const authored = await empty.reader.save(empty.loaded.slides, {
			presentationProperties: { laserPointerColor: '#0000ff' },
		});
		const reopened = await new PptxHandler().load(Uint8Array.from(authored).buffer);
		expect(reopened.presentationProperties?.laserPointerColor).toMatch(/^#0000ff$/iu);
	});
});

describe('browsed slide-show status bar', () => {
	const BROWSE_URI = '{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}';
	const browsed = (extension = '') =>
		properties(extension).replace('<p:present/>', '<p:browse showScrollbar="0"/>');

	it('loads the authored status bar and updates it independently of the scrollbar', async () => {
		const { reader, loaded } = await loadDeck(
			browsed(
				`<p:ext uri="${BROWSE_URI}"><alt:browseMode xmlns:alt="${POWERPOINT_NS}" showStatus="false"/></p:ext>`,
			),
		);
		expect(loaded.presentationProperties).toMatchObject({
			showType: 'browsed',
			showScrollbar: false,
			showBrowseStatus: false,
		});
		const saved = await reader.save(loaded.slides, {
			presentationProperties: { showBrowseStatus: true },
		});
		const xml = await (await JSZip.loadAsync(saved)).file(PART)?.async('string');
		expect(xml).toContain(`<alt:browseMode xmlns:alt="${POWERPOINT_NS}" showStatus="1"`);
		const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
		expect(reopened.presentationProperties).toMatchObject({
			showType: 'browsed',
			showScrollbar: false,
			showBrowseStatus: true,
		});
		expect(reopened.presentationProperties?.laserPointerColor).toMatch(/^#ff0000$/iu);
	});

	it('does not add the extension to an unset deck on a scrollbar-only edit', async () => {
		const { reader, loaded } = await loadDeck(browsed());
		expect(loaded.presentationProperties?.showBrowseStatus).toBeUndefined();
		const saved = await reader.save(loaded.slides, {
			presentationProperties: { showScrollbar: true },
		});
		const xml = await (await JSZip.loadAsync(saved)).file(PART)?.async('string');
		expect(xml).not.toContain(BROWSE_URI);
		const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
		expect(reopened.presentationProperties).toMatchObject({
			showType: 'browsed',
			showScrollbar: true,
		});
		expect(reopened.presentationProperties?.showBrowseStatus).toBeUndefined();
		const authored = await reader.save(loaded.slides, {
			presentationProperties: { showBrowseStatus: false },
		});
		const authoredXml = await (await JSZip.loadAsync(authored)).file(PART)?.async('string');
		expect(authoredXml).toContain(
			`<p:ext uri="${BROWSE_URI}"><p14:browseMode xmlns:p14="${POWERPOINT_NS}" showStatus="0"`,
		);
	});
});

describe('Set Up Slide Show range', () => {
	it.each([
		[{ showSlidesFrom: 4 }, 4, 7],
		[{ showSlidesTo: 8 }, 3, 8],
		[{ showSlidesMode: 'range', showSlidesFrom: 4 }, 4, 7],
		[{ showSlidesMode: 'range', showSlidesTo: 8 }, 3, 8],
	] as const)(
		'edits a native range endpoint without resetting its counterpart',
		async (edit, from, to) => {
			const { reader, loaded } = await loadDeck(
				properties().replace('<p:sldAll/>', '<p:sldRg st="3" end="7"/>'),
				8,
			);
			const bytes = await reader.save(loaded.slides, { presentationProperties: edit });
			const reopened = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
			expect(reopened.presentationProperties).toMatchObject({
				showSlidesMode: 'range',
				showSlidesFrom: from,
				showSlidesTo: to,
			});
		},
	);

	it('does not switch the show from all slides for an endpoint-only edit', async () => {
		const { reader, loaded } = await loadDeck(properties(), 8);
		const bytes = await reader.save(loaded.slides, {
			presentationProperties: { showSlidesTo: 8 },
		});
		const reopened = await new PptxHandler().load(Uint8Array.from(bytes).buffer);
		expect(reopened.presentationProperties?.showSlidesMode).toBe('all');
		expect(reopened.presentationProperties?.showSlidesTo).toBeUndefined();
	});
});
