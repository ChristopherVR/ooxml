import JSZip from 'jszip';
import { PresentationBuilder } from 'pptx-viewer-core';

import { encodePng } from '../../../src/core/drawingml/raster-encode';

/** Colour bands make the crop visible without relying on image interpolation at an edge. */
export async function croppedBackgroundDeck(
	geometry: 'source' | 'outset' | 'destination' | 'combined-outset' | 'offset' | 'alpha' = 'source',
): Promise<Uint8Array> {
	const side = 64;
	const rgb = new Uint8Array(side * side * 3);
	const alpha = geometry === 'alpha' ? new Uint8Array(side * side) : undefined;
	for (let y = 0; y < side; y++) {
		for (let x = 0; x < side; x++) {
			const offset = (y * side + x) * 3;
			rgb[offset] = 20 + Math.floor(x / 16) * 60;
			rgb[offset + 1] = 20 + Math.floor(y / 16) * 60;
			rgb[offset + 2] = 180;
			if (alpha) alpha[y * side + x] = x < 16 ? 0 : x < 32 ? 128 : 255;
		}
	}
	const { handler, createSlide } = await PresentationBuilder.create();
	try {
		const slide = createSlide('Blank')
			.addShape('rect', {
				x: 420,
				y: 200,
				width: 100,
				height: 40,
				fill: { type: 'solid', color: '#eecc00' },
			})
			.build();
		slide.backgroundImage = `data:image/png;base64,${Buffer.from(encodePng(side, side, rgb, alpha)).toString('base64')}`;
		const zip = await JSZip.loadAsync(await handler.save([slide]));
		const path = 'ppt/slides/slide1.xml';
		const xml = await zip.file(path)?.async('string');
		if (!xml?.includes('</a:blip><a:stretch>'))
			throw new Error('Missing authored background image');
		const authoredBack =
			geometry === 'alpha'
				? xml.replace('</a:blip><a:stretch>', '<a:alphaModFix amt="50000"/></a:blip><a:stretch>')
				: geometry === 'combined-outset'
					? xml.replace(
							'</a:blip><a:stretch><a:fillRect></a:fillRect>',
							'</a:blip><a:srcRect l="25000" t="25000" b="25000"/><a:stretch><a:fillRect l="-20000" t="-25000" r="-10000" b="-15000"/>',
						)
					: geometry === 'source' || geometry === 'outset'
						? xml.replace(
								'</a:blip><a:stretch>',
								geometry === 'outset'
									? '</a:blip><a:srcRect l="-25000" t="-20000" r="-15000" b="25000"/><a:stretch>'
									: '</a:blip><a:srcRect l="25000" t="25000" b="25000"/><a:stretch>',
							)
						: xml.replace(
								'<a:stretch><a:fillRect></a:fillRect></a:stretch>',
								geometry === 'offset'
									? '<a:stretch><a:fillRect l="25000" r="-25000" t="25000" b="-25000"/></a:stretch>'
									: '<a:stretch><a:fillRect l="20000" r="10000" t="-25000" b="15000"/></a:stretch>',
							);
		if (authoredBack === xml) throw new Error('Missing background picture stretch');
		zip.file(path, authoredBack);
		return await zip.generateAsync({ type: 'uint8array' });
	} finally {
		handler.dispose();
	}
}
