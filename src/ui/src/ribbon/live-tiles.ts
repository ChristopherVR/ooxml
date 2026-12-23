/** Draws a tile's own preview: SVG markup, or nothing to keep the tile's stand-in. */
export type LiveTileDraw = () => string | undefined;

export interface LiveTile {
	/** The tile in the page; it is drawn once it scrolls into view. */
	element: Element;
	draw: LiveTileDraw;
}

/**
 * Previews that cost too much to draw all at once (a SmartArt layout run for its tile). A tile
 * shows its stand-in first; its own drawing is made when it is in view and the page is idle, one
 * tile at a time, and kept for as long as its `draw` function lives.
 */
export class LiveTiles {
	private readonly drawn = new WeakMap<LiveTileDraw, string>();
	private readonly waiting = new Map<Element, LiveTileDraw>();
	private readonly queue = new Set<LiveTileDraw>();
	private observer: IntersectionObserver | undefined;
	private cancelIdle: (() => void) | undefined;

	/** `changed` runs after each drawing; the owner then renders with {@link svg}. */
	constructor(private readonly changed: () => void) {}

	/** The finished drawing of `draw`, if there is one. */
	svg(draw: LiveTileDraw | undefined): string | undefined {
		return (draw && this.drawn.get(draw)) || undefined;
	}

	/** Follow exactly `tiles`; the ones already drawn need nothing more. */
	show(tiles: readonly LiveTile[]): void {
		const open = new Map(
			tiles.filter(({ draw }) => !this.drawn.has(draw)).map(({ element, draw }) => [element, draw]),
		);
		const wanted = new Set(open.values());
		for (const draw of this.queue) if (!wanted.has(draw)) this.queue.delete(draw);
		for (const element of this.waiting.keys())
			if (!open.has(element)) {
				this.waiting.delete(element);
				this.observer?.unobserve(element);
			}
		for (const [element, draw] of open) {
			if (this.queue.has(draw)) continue;
			const known = this.waiting.has(element);
			this.waiting.set(element, draw);
			if (!known) this.watch(element);
		}
		if (this.queue.size > 0) this.schedule();
	}

	/** Forget the tiles and stop drawing; finished drawings stay. */
	stop(): void {
		this.observer?.disconnect();
		this.observer = undefined;
		this.waiting.clear();
		this.queue.clear();
		this.cancelIdle?.();
		this.cancelIdle = undefined;
	}

	private watch(element: Element): void {
		if (typeof IntersectionObserver !== 'function') {
			this.enqueue(element);
			return;
		}
		this.observer ??= new IntersectionObserver((entries) => {
			for (const { isIntersecting, target } of entries) if (isIntersecting) this.enqueue(target);
			if (this.queue.size > 0) this.schedule();
		});
		this.observer.observe(element);
	}

	private enqueue(element: Element): void {
		const draw = this.waiting.get(element);
		if (!draw) return;
		this.waiting.delete(element);
		this.observer?.unobserve(element);
		this.queue.add(draw);
	}

	private schedule(): void {
		if (this.cancelIdle) return;
		const next = () => this.next();
		if (typeof requestIdleCallback === 'function') {
			const id = requestIdleCallback(next, { timeout: 500 });
			this.cancelIdle = () => cancelIdleCallback(id);
		} else {
			const id = setTimeout(next, 16);
			this.cancelIdle = () => clearTimeout(id);
		}
	}

	private next(): void {
		this.cancelIdle = undefined;
		const [draw] = this.queue;
		if (!draw) return;
		this.queue.delete(draw);
		let svg: string | undefined;
		try {
			svg = draw();
		} catch {
			// The stand-in stays.
		}
		// An empty drawing is remembered too, so a tile that cannot be drawn is not tried again.
		this.drawn.set(draw, svg ?? '');
		if (this.queue.size > 0) this.schedule();
		if (svg) this.changed();
	}
}
