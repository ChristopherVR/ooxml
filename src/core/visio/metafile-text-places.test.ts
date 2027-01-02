import { convertMetafileToSvgTree } from 'emf-converter';
import { expect, it } from 'vitest';
import { textEmf } from '../drawingml/test-support/text-emf';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { convertMetafileToImage } from './metafile-image';
import { inspectMetafileImage } from './metafile-markup';

it('keeps a text with recorded letter widths as one element', async () => {
	const result = await convertMetafileToImage(
		textEmf('KC11', [60, 60, 60, 60]),
		convertMetafileToSvgTree as VisioMetafileTreeConverter,
	);
	const bytes = 'image' in result ? result.image.bytes : new Uint8Array();
	const texts = new TextDecoder().decode(bytes).match(/<text [^>]*>[^<]*/gu);
	expect(texts).toHaveLength(1);
	expect(texts![0]).toMatch(/ x="10[ ,]+70[ ,]+130[ ,]+190".*>KC11$/u);
	expect(inspectMetafileImage(bytes)).toBeDefined();
});
