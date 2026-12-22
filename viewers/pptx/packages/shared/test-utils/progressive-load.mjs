import { vi } from 'vitest';

/** Long enough to open for editing before all of it has parsed (`PROGRESSIVE_OPEN_MIN_SLIDES`). */
export const LONG_DECK = 48;

/** A real package of `LONG_DECK` slides whose text is `Slide <n>`. */
export async function longPresentation(Handler) {
	const { handler, createSlide } = await Handler.create({ title: 'Long', initialSlideCount: 0 });
	try {
		const slides = Array.from({ length: LONG_DECK }, (_, index) =>
			createSlide('Blank')
				.addText(`Slide ${index + 1}`, { x: 50, y: 50, width: 400, height: 60 })
				.build(),
		);
		return await handler.save(slides);
	} finally {
		handler.dispose();
	}
}

/**
 * Let the parser deliver its first `count` slides and hold it there: `entered` resolves then,
 * `release()` parses the rest and `fail()` makes the load reject. `amend` changes the loaded deck.
 */
export function holdPresentationParse(Handler, count = 12, amend = (data) => data) {
	let release;
	let fail;
	const gate = new Promise((resolve, reject) => {
		release = resolve;
		fail = () => reject(new Error('The package is damaged.'));
	});
	gate.catch(() => undefined);
	let started;
	const entered = new Promise((resolve) => {
		started = resolve;
	});
	const load = Handler.prototype.load;
	vi.spyOn(Handler.prototype, 'load').mockImplementation(function (buffer, options) {
		const show = options?.onSlideLoaded;
		if (!show) {
			return load.call(this, buffer, options);
		}
		const loaded = load.call(this, buffer, {
			...options,
			async onSlideLoaded(progress) {
				await show(progress);
				if (progress.index === count - 1) {
					started();
					await gate;
				}
			},
		});
		return loaded.then(amend);
	});
	return { entered, release, fail };
}

/** The text of each slide's first own element, or `null` for a slide that has not parsed. */
export function slideTitles(slides) {
	return slides.map((slide) => slide.elements.at(-1)?.text ?? null);
}
