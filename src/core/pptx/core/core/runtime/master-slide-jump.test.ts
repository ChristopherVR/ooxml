import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../PptxHandler';
import { isImageLikeElement } from '../../types';

const png =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

it.each(['layout', 'master'] as const)('saves index-only slide jumps on a %s', async (target) => {
	const { handler, createSlide } = await PresentationBuilder.create();
	const first = createSlide('Blank');
	first.addImage(png, { x: 20, y: 20, width: 100, height: 100 });
	const second = createSlide('Blank');
	const source = new PptxHandler();
	const bytes = await handler.save([first.build(), second.build()]);
	const doc = await source.load(Uint8Array.from(bytes).buffer);
	const master = doc.slideMasters?.[0];
	const layout = master?.layouts?.find(({ path }) => path === doc.slides[0]?.layoutPath);
	const picture = doc.slides[0]?.elements.find(isImageLikeElement);
	if (!master || !layout || !picture) throw new Error('Missing slide, picture, or template');
	const destination = target === 'master' ? master : layout;
	destination.elements = [
		...(destination.elements ?? []),
		{
			...picture,
			id: 'linked-picture',
			actionClick: { action: 'ppaction://hlinksldjump', targetSlideIndex: 1 },
			actionHover: { action: 'ppaction://hlinksldjump', targetSlideIndex: 99 },
		},
	];

	const saved = await source.save(doc.slides, { slideMasters: [master] });
	const zip = await JSZip.loadAsync(saved);
	const piece = await zip.file(destination.path)!.async('string');
	const relsPath = destination.path.replace(/\/([^/]+)$/u, '/_rels/$1.rels');
	const rels = await zip.file(relsPath)!.async('string');
	const actionRel = piece.match(
		/<a:hlinkClick r:id="([^"]+)" action="ppaction:\/\/hlinksldjump"/u,
	)?.[1];
	expect(actionRel).toBeTruthy();
	expect(rels).toContain(
		`Id="${actionRel}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide2.xml"`,
	);
	expect(piece).not.toContain('<a:hlinkHover');
	const reload = await new PptxHandler().load(Uint8Array.from(saved).buffer);
	const outputMaster = reload.slideMasters?.[0];
	const output =
		target === 'master'
			? outputMaster
			: outputMaster?.layouts?.find(({ path }) => path === layout.path);
	expect(output?.elements?.find(isImageLikeElement)?.actionClick?.url).toBe('../slides/slide2.xml');
});
