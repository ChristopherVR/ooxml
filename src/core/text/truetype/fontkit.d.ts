declare module 'fontkit/core' {
	interface Font {
		layout(
			text: string,
			features?: Record<string, boolean>,
		): {
			glyphs: readonly { id: number; codePoints: readonly number[] }[];
			positions: readonly { xAdvance: number; xOffset: number; yOffset: number }[];
		};
	}
	export function create(data: Uint8Array): Font | { fonts: readonly Font[] };
	export function registerFormat(format: unknown): void;
	export function registerShaper(shaper: unknown): void;
}

declare module 'fontkit/formats/TTFFont' {
	export const TTFFont: unknown;
}

declare module 'fontkit/formats/TrueTypeCollection' {
	export const TrueTypeCollection: unknown;
}

declare module 'fontkit/shapers/IndicShaper' {
	export const IndicShaper: unknown;
}
