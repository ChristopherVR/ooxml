// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { TextRun } from '../model';

/**
 * CSS for Word's toggle text effects: outline (hollow letters), shadow, emboss and engrave
 * (`w:imprint`). Word draws emboss and engrave in place of outline and shadow, so they win.
 */
export function textEffectStyle(
	run: Pick<TextRun, 'outline' | 'shadow' | 'emboss' | 'imprint'>,
): string {
	// Approximations: a light edge on one side and a dark one on the other.
	if (run.emboss) return 'text-shadow:-0.04em -0.04em 0 #ffffff,0.06em 0.06em 0 rgba(0,0,0,0.45)';
	if (run.imprint) return 'text-shadow:0.04em 0.04em 0 #ffffff,-0.06em -0.06em 0 rgba(0,0,0,0.45)';
	const css: string[] = [];
	if (run.outline)
		css.push('-webkit-text-stroke:0.6px currentColor;-webkit-text-fill-color:transparent');
	if (run.shadow) css.push('text-shadow:0.08em 0.08em 0 rgba(0,0,0,0.35)');
	return css.join(';');
}
