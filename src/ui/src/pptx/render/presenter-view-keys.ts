/**
 * What a key of the slide show changes in Presenter View. The show keeps its pointer tool and ink
 * with the stage; Presenter View has them in the snapshot that the audience window follows, so the
 * keys for them write there while it is up.
 *
 * @module render/presenter-view-keys
 */
import type { PresentationKeyAction } from './presentation-keymap';
import type { PresentationSnapshot } from './presentation-session-types';

/** The change to the snapshot; undefined for a key that does the same as in the show. */
export function presenterKeyPatch(
	key: PresentationKeyAction,
	snapshot: PresentationSnapshot,
	slideIndex: number,
): Partial<PresentationSnapshot> | undefined {
	switch (key.action) {
		case 'pointerTool':
			return {
				pointer: {
					...(snapshot.pointer ?? { x: 0.5, y: 0.5, color: '#ef4444' }),
					tool: key.tool === 'arrow' ? 'none' : key.tool,
				},
			};
		case 'eraseAnnotations':
			return {
				inkStrokes: (snapshot.inkStrokes ?? []).filter(
					(stroke) => stroke.slideIndex !== slideIndex,
				),
			};
		case 'toggleInkMarkup':
			return { inkMarkupVisible: snapshot.inkMarkupVisible === false };
		case 'toggleBlackScreen':
			return { blackout: snapshot.blackout === 'black' ? 'none' : 'black' };
		case 'toggleWhiteScreen':
			return { blackout: snapshot.blackout === 'white' ? 'none' : 'white' };
		default:
			return undefined;
	}
}
