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

async function loadDeck(xml: string) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build());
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
