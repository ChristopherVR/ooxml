import JSZip from 'jszip';
import { PptxHandler, PresentationBuilder } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import { renameFixtureParts } from '../../../__tests__/helpers/rename-package-parts';
import { PptxSaveState } from './PptxSaveSessionBuilder';

const pixel =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const other =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';

describe('PptxSaveState media part names', () => {
	it('never allocates a name that differs from an existing part only by case', () => {
		const zip = new JSZip();
		zip.file('ppt/Media/image1.png', '');
		zip.file('ppt/MEDIA/audio1.wav', '');
		zip.file('ppt/media/image2.png', '');
		const state = new PptxSaveState({ zip, commentAuthorMap: new Map(), emuPerPx: 9525 });
		expect(state.nextMediaPath('png')).toBe('ppt/media/image3.png');
		expect(state.nextMediaPath('wav', 'audio')).toBe('ppt/media/audio2.wav');
		expect(state.nextMediaPath('PNG')).toBe('ppt/media/image4.PNG');
	});

	it.each(['background', 'ordinary'])(
		'saves a new %s picture into a deck with ppt/Media/ parts',
		async (kind) => {
			const { handler, createSlide } = await PresentationBuilder.create();
			const built = await handler.save([
				{ ...createSlide('Blank').build(), backgroundImage: pixel },
				createSlide('Blank').build(),
			]);
			handler.dispose();
			const deck = await renameFixtureParts(
				built,
				new Map([['ppt/media/image1.png', 'ppt/Media/image1.png']]),
			);
			const editor = new PptxHandler(),
				reader = new PptxHandler();
			try {
				const { slides } = await editor.load(deck.slice().buffer);
				const { createSlide: make, handler: builder } = await PresentationBuilder.create();
				const picture = make('Blank').addImage(other, { x: 0, y: 0, width: 10, height: 10 });
				builder.dispose();
				const added =
					kind === 'background'
						? { backgroundImage: other }
						: { elements: [picture.build().elements[0]!] };
				const saved = await editor.save([slides[0]!, { ...slides[1]!, ...added, isDirty: true }]);
				const names = Object.keys((await JSZip.loadAsync(saved)).files).map((name) =>
					name.toLowerCase(),
				);
				expect(new Set(names).size).toBe(names.length);
				const reopened = await reader.load(Uint8Array.from(saved).buffer, {
					eagerDecodeImages: true,
					preferDataUrls: true,
				});
				const second = reopened.slides[1]!;
				expect(reopened.slides[0]!.backgroundImage).toBe(pixel);
				expect(kind === 'background' ? second.backgroundImage : second.elements[0]).toEqual(
					kind === 'background' ? other : expect.objectContaining({ imageData: other }),
				);
			} finally {
				editor.dispose();
				reader.dispose();
			}
		},
	);
});
