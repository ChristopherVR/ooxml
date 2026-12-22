// Shape Format > Text Fill on WordArt: a theme colour, a standard one or any other. Loaded with its
// first use, with the colour grid.
import type { DrawingColor, WordArtStyle } from 'ooxml-core/drawingml';
import {
	wordArtColors,
	wordArtGradientStops,
	wordArtSolidFill,
} from 'ooxml-core/drawingml/word-art-edit';
import { drawingSchemeColors, type Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { createWordArtColorGrid } from '../../form/word-art-color-grid';
import { showDialog } from '../dialogs/frame';

/** The solid fill picked in place of that of `style`; undefined when none was. */
export async function pickWordArtFill(
	ctx: EditorContext,
	heading: string,
	style: WordArtStyle,
	workbookTheme: Workbook['theme'],
): Promise<Pick<WordArtStyle, 'fill' | 'fillColor'> | undefined> {
	const colors = drawingSchemeColors(workbookTheme);
	const theme = { scheme: (name: string) => colors[name] };
	let picked: DrawingColor | undefined;
	const grid = createWordArtColorGrid(ctx.host.ownerDocument, {
		locale: ctx.locale(),
		theme,
		onPick: (color) => {
			picked = color;
			grid.update(color, 'fill');
		},
	});
	const current = wordArtGradientStops(style).stops[0];
	if (current) grid.update(current.color, 'fill');
	const confirmed = await showDialog(ctx, {
		name: 'drawing-color',
		heading,
		body: grid.element,
		submit: () => true,
	});
	return confirmed && picked ? wordArtSolidFill(picked, wordArtColors(theme)) : undefined;
}
