import { describe, expect, it } from 'vitest';
import type { XmlObject } from '../../types';
import { PptxContentTypesBuilder } from './PptxContentTypesBuilder';
import { PptxMediaDataParser } from './PptxMediaDataParser';
import { PptxShapeEffectStyleExtractor } from './PptxShapeEffectStyleExtractor';

// A media file extension or a preset shadow name read from the file is looked
// up in a table of known values; a name that is only a member of Object.prototype is an unknown name.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('content types for a media extension that is a member of Object.prototype', () => {
	for (const name of NAMES) {
		it(`adds no Default for ppt/media/x.${name}`, () => {
			const result = new PptxContentTypesBuilder().applySlideAndMediaUpdates({
				contentTypesData: { Types: { Default: [], Override: [] } } as XmlObject,
				slidePaths: [],
				usedMediaPaths: new Set([`ppt/media/x.${name}`, 'ppt/media/y.png']),
				slideContentType: 'application/x-slide',
			});
			const defaults = (result['Types'] as XmlObject)['Default'] as XmlObject[];
			expect(defaults).toStrictEqual([{ '@_Extension': 'png', '@_ContentType': 'image/png' }]);
		});
	}
});

describe('media mime type for an extension that is a member of Object.prototype', () => {
	const parser = new PptxMediaDataParser({
		slideRelsMap: new Map(),
		externalRelsMap: new Map(),
		resolvePath: (_base, relative) => relative,
		getPathExtension: (pathValue) => pathValue.split('.').pop(),
	});
	it('still resolves a real extension', () => {
		expect(parser.getMediaMimeType('media/x.mp4')).toBe('video/mp4');
	});
	for (const name of NAMES) {
		it(`gives no mime type for media/x.${name}`, () => {
			expect(parser.getMediaMimeType(`media/x.${name}`)).toBeUndefined();
		});
	}
});

describe('preset shadow name that is a member of Object.prototype', () => {
	const extractor = new PptxShapeEffectStyleExtractor({
		emuPerPx: 9525,
		parseColor: () => undefined,
		extractColorOpacity: () => undefined,
		ensureArray: (value) => (Array.isArray(value) ? value : value ? [value as XmlObject] : []),
	});
	const shadow = (preset: string) => {
		const style = extractor.extractPresetShadowStyle({
			'a:effectLst': { 'a:prstShdw': { '@_prst': preset, '@_dist': '38100', '@_dir': '2700000' } },
		});
		return { ...style, presetShadowName: undefined };
	};
	it('still resolves a real preset', () => {
		expect(shadow('shdw1').shadowBlur).not.toBe(4);
	});
	for (const name of NAMES) {
		it(`reads ${JSON.stringify(name)} like an unknown preset`, () => {
			expect(shadow(name)).toStrictEqual(shadow('notAName'));
		});
	}
});
