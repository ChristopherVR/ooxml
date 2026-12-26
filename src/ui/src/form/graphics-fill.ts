import type {
	DrawingColor,
	DrawingColorTheme,
	DrawingPictureEffect,
	PictureEffectPatch,
} from 'ooxml-core/drawingml';

import { createInsertDialogFrame } from '../dialog/insert-dialog-frame';
import { createWordArtColorGrid } from './word-art-color-grid';

interface GraphicsFillOptions {
	heading: string;
	reset: string;
	cancel: string;
	close: string;
	apply: string;
	/** Names the colours. */
	locale: string;
	/** The document's theme: a theme swatch stores the theme colour, so the icon follows a new theme. */
	theme?: DrawingColorTheme | undefined;
}

/** Graphics Fill of an icon: a theme, standard or custom colour, or none (No Recolor). */
export function pickGraphicsFill(
	host: HTMLElement | ShadowRoot,
	effects: readonly DrawingPictureEffect[] | undefined,
	options: GraphicsFillOptions,
): Promise<PictureEffectPatch | undefined> {
	const doc = host.ownerDocument;
	const body = doc.createElement('div');
	const fill = effects?.find((effect) => effect.kind === 'standard' && effect.name === 'clrRepl');
	let picked: DrawingColor | undefined;
	const reset = doc.createElement('button');
	reset.type = 'button';
	reset.textContent = options.reset;
	reset.disabled = !fill;
	reset.style.marginBlockStart = '12px';
	return new Promise((resolve) => {
		const grid = createWordArtColorGrid(doc, {
			locale: options.locale,
			theme: options.theme,
			onPick(color) {
				picked = color;
				grid.update(color, 'fill');
				sync();
			},
		});
		grid.update(fill?.kind === 'standard' ? fill.colors?.[0] : undefined, 'fill');
		body.append(grid.element, reset);
		const frame = createInsertDialogFrame(
			host,
			body,
			() => {
				if (!picked) return;
				resolve({ standard: { name: 'clrRepl', colors: [picked] } });
				frame.dialog.close();
			},
			() => {
				resolve(undefined);
				frame.dialog.remove();
			},
		);
		const sync = () =>
			frame.sync(options.heading, options.close, options.cancel, options.apply, Boolean(picked));
		reset.addEventListener('click', () => {
			resolve({ removeStandard: 'clrRepl' });
			frame.dialog.close();
		});
		sync();
		frame.dialog.show();
	});
}
