// Word 2010's text effects (`w14`) on a run of the Word PDF export: the fill (also a gradient, a
// transparent colour or none), the outline over it, and the glow and shadow beneath, as the pages
// paint them. DOM-free.
import { wordArtGradientPaint } from '../../drawingml/word-art-gradient';
import type { PdfTextSpacing, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutFragment } from '../layout/index';
import type { LayoutTextEffects } from '../layout/input';
import { isEffectOff } from '../text-effect-color';
import type { TextEffectColor } from '../text-effects';
import type { DocxPdfReportBuilder } from './pdf-report';
import { paintRunShadow, TextRecorder } from './pdf-text-recorder';
import { paintGradient, rgb } from './pdf-word-art-geometry';

/** What paints the effects: it comes with the drawings (`pdf-drawings.ts`). */
export type RunEffects = Pick<
	typeof import('./pdf-run-effects'),
	'paintsRunEffects' | 'paintRunEffects'
>;

const EMU_PER_PX = 9525;

/** Whether the run's effects paint more than letters of its colour. */
export function paintsRunEffects({ textEffects, color }: LayoutFragment): boolean {
	const { textFill: fill, textOutline: line, textShadow, textGlow } = textEffects ?? {};
	const own = fill?.color;
	return !!(
		(fill && (fill.gradient || fill.none)) ||
		textEffects?.reflection ||
		(own && (own.alpha || `#${own.srgb}`.toLowerCase() !== color?.toLowerCase())) ||
		(line && !line.none && line.widthEmu > 0) ||
		(textShadow && !isEffectOff(textShadow)) ||
		(textGlow && !isEffectOff(textGlow))
	);
}

const opacityOf = (color: TextEffectColor | undefined) => 1 - (color?.alpha ?? 0) / 100_000;

export function paintRunEffects(
	page: PdfVectorPage,
	effects: LayoutTextEffects,
	[x, top, width, height]: [number, number, number, number],
	report: DocxPdfReportBuilder,
	/** Writes the letters, on `page` or on the recorder, in the way that `spacing` says. */
	write: (page: PdfVectorPage, spacing: PdfTextSpacing) => void,
): void {
	const { textFill: fill, textOutline: line, textShadow: shadow, textGlow: glow } = effects;
	const soft = (color: TextEffectColor | undefined, blurEmu: number, dx = 0, dy = 0) => {
		const recorder = new TextRecorder();
		write(recorder, {});
		const blur = blurEmu / EMU_PER_PX;
		const effect = { color: color?.srgb ?? '000000', dx, dy, blur, opacity: opacityOf(color) };
		page.save();
		paintRunShadow(page, recorder.runs, effect, report);
		page.restore();
	};
	if (glow && !isEffectOff(glow)) soft(glow.color, glow.rad);
	if (shadow && !isEffectOff(shadow)) {
		const angle = (shadow.dir / 60000) * (Math.PI / 180);
		const distance = shadow.dist / EMU_PER_PX;
		soft(shadow.color, shadow.blurRad, Math.cos(angle) * distance, Math.sin(angle) * distance);
	}
	if (effects.reflection) report.note('Reflections of text were left out.');
	const { gradient, color } = fill ?? {};
	const paint = gradient && wordArtGradientPaint({ fill: gradient.end, gradient });
	page.save();
	if (paint) {
		write(page, { clipped: true });
		paintGradient(page, paint, [x, top, width, height]);
	} else if (fill?.none) write(page, { invisible: true });
	else {
		if (color?.srgb) {
			const { r, g, b } = rgb(color.srgb);
			page.fillColor(r, g, b);
			if (opacityOf(color) < 1) page.alpha(opacityOf(color));
		}
		write(page, {});
	}
	page.restore();
	if (!line || line.none || !(line.widthEmu > 0)) return;
	const { r, g, b } = rgb(line.color?.srgb ?? '000000');
	page.save();
	page.strokeColor(r, g, b);
	if (opacityOf(line.color) < 1) page.alpha(opacityOf(line.color));
	page.lineStyle(line.widthEmu / EMU_PER_PX, 0, 1);
	// The same letters again: they are read once.
	page.beginActualText('');
	write(page, { outlined: true });
	page.endMarked();
	page.restore();
}
