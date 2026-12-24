import type { Locator } from '@playwright/test';

/** Per-channel slack for anti-aliasing, a translucent outline over the colour and scaled patterns. */
const CHANNEL_TOLERANCE = 64;

/** Share (0 to 1) of the pixels `target` paints that are close to each colour, from a screenshot. */
export async function colourShares(
	target: Locator,
	colours: readonly (readonly number[])[],
	tolerance = CHANNEL_TOLERANCE,
): Promise<number[]> {
	// A gallery re-renders its tiles as previews arrive; a replaced tile reads as unpainted.
	const shot = await target.screenshot().catch(() => undefined);
	if (!shot) {
		return colours.map(() => 0);
	}
	return target.page().evaluate(
		async ({ png, colours, tolerance }) => {
			const blob = await (await fetch(`data:image/png;base64,${png}`)).blob();
			const bitmap = await createImageBitmap(blob);
			const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
			const context = canvas.getContext('2d')!;
			context.drawImage(bitmap, 0, 0);
			const { data } = context.getImageData(0, 0, bitmap.width, bitmap.height);
			const counts = colours.map(() => 0);
			for (let offset = 0; offset < data.length; offset += 4) {
				colours.forEach((rgb, index) => {
					if (rgb.every((channel, c) => Math.abs(data[offset + c] - channel) <= tolerance)) {
						counts[index] += 1;
					}
				});
			}
			return counts.map((count) => count / (data.length / 4));
		},
		{ png: shot.toString('base64'), colours, tolerance },
	);
}
