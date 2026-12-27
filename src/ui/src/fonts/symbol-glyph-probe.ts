import type { SymbolGlyphProbe } from 'ooxml-core/text';

interface WidthContext {
	font: string;
	measureText(text: string): { width: number };
}

let probeContext: WidthContext | null | undefined;
const probeCache = new Map<string, boolean>();

function widthContext(): WidthContext | null {
	if (probeContext === undefined) {
		try {
			probeContext =
				typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d');
		} catch {
			probeContext = null;
		}
	}
	return probeContext;
}

/**
 * Canvas probe: a glyph the font lacks is drawn by the fallback, so its advance
 * matches the fallback's own in two unrelated generic families. Without a
 * canvas (server rendering, tests) the font counts as missing, as it is on most
 * devices.
 */
export const canvasSymbolGlyphProbe: SymbolGlyphProbe = (family, char) => {
	const key = `${family.toLowerCase()}\u0000${char}`;
	const cached = probeCache.get(key);
	if (cached !== undefined) return cached;
	const ctx = widthContext();
	let painted = false;
	if (ctx) {
		const quoted = `"${family.replace(/["\\]/g, '')}"`;
		painted = ['monospace', 'serif'].some((generic) => {
			ctx.font = `72px ${generic}`;
			const fallback = ctx.measureText(char).width;
			ctx.font = `72px ${quoted}, ${generic}`;
			return Math.abs(ctx.measureText(char).width - fallback) > 0.01;
		});
	}
	// A font can arrive after the first render (embedded or host supplied).
	// Never retain a negative result across that load.
	if (painted) probeCache.set(key, true);
	return painted;
};

/** Forget the probe answers: the faces of the page changed (host fonts added or removed). */
export function resetSymbolGlyphProbeCache(): void {
	probeCache.clear();
}
