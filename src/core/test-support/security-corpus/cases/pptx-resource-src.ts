// `getImageSrc` and `zoomPreviewSource` use the same checks; their modules reach the relaxed
// pptx renderer, which this strict project does not compile, so their own tests cover them.
import JSZip from 'jszip';

import { cssPaint } from '../../../color/css-paint';
import { cssPictureUrl } from '../../../opc/css-url';
import { PptxHandler } from '../../../pptx/core/PptxHandler';
import { PresentationBuilder } from '../../../pptx/core/builders/sdk/PresentationBuilder';
import {
	captionTrackSrc,
	isSafeImageSrc,
	mediaElementSrc,
	model3dPosterSrc,
} from '../../../../ui/src/pptx/render/resource-src';
import type { SecurityCase } from '../case';

// The model's resource fields hold whatever a deck, a JSON import or a collaborator wrote. Every
// binding handed them to `<img>`, `<video>`, `<audio>`, `<track>` and posters as they were.
const HOSTILE = [
	'javascript:',
	' javascript:',
	'java\tscript:',
	'vbscript:',
	'data:text/html,<p>',
	'//pictures.test/a.png',
	'\\\\pictures.test\\a.png',
];
const PNG = 'data:image/png;base64,AA==';

export const cases: readonly SecurityCase[] = [
	{
		name: 'a model resource url reaches a picture, clip or caption only through the scheme allow-list',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const none = new Map<string, string>();
			const drawn = HOSTILE.flatMap((url) => [
				isSafeImageSrc(url) ? url : undefined,
				model3dPosterSrc({ posterImage: url }),
				mediaElementSrc({ mediaData: url }, none),
				captionTrackSrc({ src: url }),
			]);
			return {
				drawn: drawn.filter((value) => value !== undefined),
				fallback: model3dPosterSrc({ posterImage: HOSTILE[0], imageData: PNG }),
			};
		},
		expected: { drawn: [], fallback: PNG },
	},
	{
		name: 'a picture address and a gradient stay one css value, or are not painted',
		limits: { ms: 1000, heapMb: 64 },
		run() {
			const added = 'data:image/png;base64,AA=="), url("https://pictures.test/a.png';
			return {
				pictures: [added, ...HOSTILE].map((url) => {
					const css = cssPictureUrl(url);
					return css === undefined ? undefined : css.split('"').length - 1;
				}),
				gradients: [
					'linear-gradient(red, blue)',
					'linear-gradient(red, blue), url(https://pictures.test/a.png)',
					'red;color:blue',
					'url("data:image/svg+xml,a)b")',
				].map(cssPaint),
			};
		},
		// One pair of quotes: the address inside them is one address.
		expected: {
			pictures: [2, ...HOSTILE.map(() => undefined)],
			gradients: ['linear-gradient(red, blue)', undefined, undefined, undefined],
		},
	},
	{
		name: 'a picture relationship that carries its data gives a picture address or none',
		limits: { ms: 6_000, heapMb: 256 },
		async run() {
			const targets = [PNG, 'data:text/html,&lt;p>', 'data:x&quot;), url(&quot;y'];
			const { handler, data, createSlide } = await PresentationBuilder.create();
			data.slides.push(createSlide('Blank').build());
			const zip = await JSZip.loadAsync(await handler.save(data.slides));
			const part = 'ppt/slides/slide1.xml';
			const rels = 'ppt/slides/_rels/slide1.xml.rels';
			const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
			const edit = async (path: string, before: string, added: string) => {
				const xml = (await zip.file(path)?.async('string')) ?? '';
				if (!xml.includes(before)) throw new Error(`${path} has no ${before}`);
				zip.file(
					path,
					xml.replace(before, () => added + before),
				);
			};
			await edit(
				rels,
				'</Relationships>',
				targets
					.map(
						(target, i) =>
							`<Relationship Id="rIdP${i}" Type="${type}" Target="${target}" TargetMode="External"/>`,
					)
					.join(''),
			);
			await edit(
				part,
				'</p:spTree>',
				targets
					.map(
						(_, i) =>
							`<p:pic><p:nvPicPr><p:cNvPr id="${90 + i}" name="P${i}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP${i}"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="95250" cy="95250"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr></p:pic>`,
					)
					.join(''),
			);
			const loaded = await new PptxHandler().load(await zip.generateAsync({ type: 'arraybuffer' }));
			return loaded.slides[0]?.elements.map((element) => {
				const picture = element as { imageData?: string; imagePath?: string };
				return [picture.imagePath, picture.imageData];
			});
		},
		expected: [
			[PNG, PNG],
			[undefined, undefined],
			[undefined, undefined],
		],
	},
];
