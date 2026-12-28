import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { parseRelationships } from '../../../opc/relationships';
import { loadBuiltinSmartArtStyleDefinitionXml } from '../../../diagram/builtin/style-definitions';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import type { SmartArtPptxElement } from '../../core/types/elements';
import { textSmartArtData } from '../../core/utils/smartart-builtin-layouts/text-layout';
import { readCorpusFixture } from './real-world-corpus-helpers';

const BLOCKS = 'urn:microsoft.com/office/officeart/2005/8/layout/default';
const URL = 'https://example.com/page';

/** The text of a node or drawn shape that links somewhere, with where it leads. */
function linksOf(slides: PptxSlide[]) {
	const diagram = slides[0]!.elements.find(
		(element) => element.type === 'smartArt' && element.name === 'Linked',
	) as SmartArtPptxElement;
	const data = diagram.smartArtData!;
	const nodes = data.nodes.flatMap((node) =>
		(node.paragraphs ?? []).flatMap((paragraph) =>
			paragraph.items.flatMap((item) =>
				item.kind === 'run' && item.run.style?.hyperlink
					? [[item.run.text, item.run.style.hyperlink]]
					: [],
			),
		),
	);
	const drawn = (data.drawingShapes ?? []).flatMap((shape) =>
		(shape.textSegments ?? []).flatMap((segment) =>
			segment.style.hyperlink ? [[segment.text, segment.style.hyperlink]] : [],
		),
	);
	return { nodes, drawn };
}

describe('links of text converted to SmartArt on save', () => {
	it('writes a relationship in the data and drawing parts and reads the links back', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load(readCorpusFixture('smartart-chart-table-mix.pptx'));
		expect(slides.length).toBeGreaterThan(1);
		const data = textSmartArtData(
			[
				{
					text: 'See the site',
					level: 0,
					runs: [
						{ text: 'See the ' },
						{ text: 'site', style: { hyperlink: URL, hyperlinkTooltip: 'Tip' } },
					],
				},
				{
					text: 'Go on',
					level: 0,
					runs: [
						{
							text: 'Go on',
							style: {
								hyperlinkAction: 'ppaction://hlinksldjump',
								hyperlinkTargetSlideIndex: 1,
							},
						},
					],
				},
			],
			BLOCKS,
			'linked',
		)!;
		const element: SmartArtPptxElement = {
			type: 'smartArt',
			id: 'linked',
			name: 'Linked',
			x: 40,
			y: 40,
			width: 600,
			height: 300,
			smartArtData: data,
		};
		slides[0]!.elements.push(element);
		slides[0]!.isDirty = true;

		data.builtinColorsXml = loadBuiltinSmartArtStyleDefinitionXml('colors', 'accent1_2');
		data.builtinQuickStyleXml = loadBuiltinSmartArtStyleDefinitionXml('style', 'simple1');
		const bytes = await handler.save(slides);
		const zip = await JSZip.loadAsync(bytes);
		const relsPaths = Object.keys(zip.files).filter((path) =>
			/ppt\/diagrams\/_rels\/(?:data|drawing)\d+\.xml\.rels$/u.test(path),
		);
		const linked = await Promise.all(
			relsPaths.map(async (path) => ({ path, xml: await zip.file(path)!.async('string') })),
		);
		const own = linked.filter(({ xml }) =>
			[...parseRelationships(xml).values()].some(({ target }) => target === URL),
		);
		expect(own).toHaveLength(2);
		for (const { path, xml } of own) {
			expect(xml).toContain(`Target="${URL}" TargetMode="External"`);
			expect(xml).toContain('Target="../slides/');
			const part = await zip.file(path.replace('_rels/', '').replace('.rels', ''))!.async('string');
			const ids = [...part.matchAll(/<a:hlinkClick[^>]*r:id="([^"]+)"/gu)].map((match) => match[1]);
			expect(ids).toHaveLength(2);
			for (const id of ids) expect(xml).toContain(`Id="${id}"`);
			expect(part).toContain('tooltip="Tip"');
			expect(part).toContain('action="ppaction://hlinksldjump"');
		}

		const parts = await Promise.all(
			Object.keys(zip.files)
				.filter((path) => /ppt\/diagrams\/(?:data|colors|quickStyle)\d+\.xml$/u.test(path))
				.map((path) => zip.file(path)!.async('string')),
		);
		expect(
			parts.some((xml) =>
				xml.includes('csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2"'),
			),
		).toBe(true);
		expect(
			parts.some((xml) =>
				xml.includes('uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"'),
			),
		).toBe(true);

		const reopened = await new PptxHandler().load(bytes);
		const links = linksOf(reopened.slides);
		expect(links.nodes).toEqual([
			['site', URL],
			['Go on', expect.stringMatching(/^slide\d+\.xml$/u)],
		]);
		expect(links.drawn).toEqual(links.nodes);
	});
});
