import { resolveDiagramColor, type DocxDiagram } from '../index';
import { diagramSchemeColors } from '../diagram-theme';
import type { ThemeCatalog } from '../index';
import { resolveDiagramDrawingStyles } from '../../diagram/drawing-theme';

type Drawing = NonNullable<DocxDiagram['drawing']>;

export interface ThemedDrawing {
	drawing: Drawing;
	/** Resolved theme colours for any scheme reference left in the drawing. */
	schemeColors: Record<string, string>;
	/** Colours whose transforms (lumMod, shade...) the resolver could not apply, by name. */
	unappliedTransforms: string[];
	/** Compatibility report: alpha is now retained for the shared SVG painter. */
	alphaDropped: boolean;
}

const isColor = (value: unknown): value is { kind: string; value: string; transforms: unknown } =>
	typeof value === 'object' &&
	value !== null &&
	typeof (value as { kind?: unknown }).kind === 'string' &&
	typeof (value as { value?: unknown }).value === 'string' &&
	Array.isArray((value as { transforms?: unknown }).transforms);

/**
 * Resolves every colour of a diagram's cached drawing against the document theme with
 * `resolveDiagramColor` (scheme references and their transforms become plain sRGB), so the shared
 * SVG renderer, which only knows base scheme colours, draws what the producing application
 * cached. Returns a copy; the model is not changed.
 */
export function themeDrawing(drawing: Drawing, theme: ThemeCatalog | undefined): ThemedDrawing {
	const unapplied = new Set<string>();
	const alphaDropped = false;
	const walk = (value: unknown): unknown => {
		if (Array.isArray(value)) return value.map(walk);
		if (typeof value !== 'object' || value === null) return value;
		if (isColor(value) && value.kind !== 'srgb') {
			const resolved = resolveDiagramColor(value as never, theme);
			if (resolved) {
				for (const name of resolved.unapplied) unapplied.add(name);
				return {
					kind: 'srgb',
					value: resolved.hex.replace(/^#/u, ''),
					transforms:
						resolved.alpha < 1
							? [{ name: 'alpha', value: String(Math.round(resolved.alpha * 100000)) }]
							: [],
				};
			}
		}
		return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, walk(entry)]));
	};
	const schemeColors = diagramSchemeColors(theme);
	return {
		drawing: walk(resolveDiagramDrawingStyles(drawing, theme?.formatScheme)) as Drawing,
		schemeColors,
		unappliedTransforms: [...unapplied],
		alphaDropped,
	};
}
