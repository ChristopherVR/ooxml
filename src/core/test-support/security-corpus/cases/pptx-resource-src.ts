// `getImageSrc` and `zoomPreviewSource` use the same checks; their modules reach the relaxed
// pptx renderer, which this strict project does not compile, so their own tests cover them.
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
];
