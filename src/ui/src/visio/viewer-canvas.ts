import type { VisioDocument, VisioPage, VisioShape } from 'ooxml-core/visio';
import type { ViewerState } from './controller';
import { compatibilityNotes, compatibilityText } from 'ooxml-core/visio/ui';
import type { TextSearchResult } from 'ooxml-core/visio/ui';
import { renderValidatedPage } from './render-svg';
import { selectedShape, shapeDetails } from './shape-inspector';
import { selectionKey } from 'ooxml-core/visio/ui';
import type { PlaceInVersion } from './received-version';

interface ShapePlace {
	shapeId: string;
	pageId: string;
}

/**
 * The drawing window: renders the current page, owns its resources, lists compatibility notes
 * and marks the selection (revealing search hits). An unrelated page update can retain the
 * current page SVG and its resources.
 */
export class ViewerCanvas {
	#document: VisioDocument | null | undefined = null;
	#page = -1;
	#layers: ViewerState['layerVisibilityOverrides'] | undefined;
	#selection: ViewerState['selectedShape'] = null;
	#selections: ViewerState['selectedShapes'] | undefined;
	#revealed: TextSearchResult | undefined;
	#inspected: VisioShape | undefined;
	#warnings: string[] = [];
	/** The paper and zoom the page was last sized for. */
	#sized: { svg: SVGSVGElement; zoom: number } | undefined;
	#svg: SVGSVGElement | null = null;
	#allShapes: SVGGElement[] = [];
	#shapesByKey = new Map<string, SVGGElement[]>();
	#shapesById = new Map<string, SVGGElement>();
	#markedSelected = new Set<SVGGElement>();
	#tabStops = new Set<SVGGElement>();
	#dispose: () => void = () => {};
	constructor(
		private readonly viewport: HTMLElement,
		private readonly notes: HTMLUListElement,
		private readonly notesPanel: HTMLElement,
		private readonly inspector: HTMLElement,
		/** Wording for a connector's description, in the viewer's language. */
		private readonly connectorText: (from: string, to: string) => string = (from, to) =>
			`Connects ${from} to ${to}`,
	) {}
	get warnings(): readonly string[] {
		return this.#warnings;
	}
	/** Force the next render to redraw the page (fonts loaded, element reconnected). */
	invalidate(): void {
		this.#document = null;
		this.#page = -1;
	}
	/** Release page resources and forget selection and search memory. */
	dispose(): void {
		this.#dispose();
		this.invalidate();
		this.#dispose = () => {};
		this.#revealed = undefined;
		this.#selection = null;
		this.#selections = undefined;
		this.#svg = null;
		this.#allShapes = [];
		this.#shapesByKey.clear();
		this.#shapesById.clear();
		this.#markedSelected.clear();
		this.#tabStops.clear();
	}
	/** Index rendered shapes once per page redraw so selection updates avoid rescanning the SVG. */
	#indexRenderedShapes(svg: SVGSVGElement | null, pageId: string): void {
		this.#svg = svg;
		this.#allShapes = [];
		this.#shapesByKey.clear();
		this.#shapesById.clear();
		this.#markedSelected.clear();
		this.#tabStops.clear();
		if (!svg) return;
		for (const node of svg.querySelectorAll<SVGGElement>('[data-shape-id]')) {
			this.#allShapes.push(node);
			const id = node.dataset.shapeId!;
			this.#shapesById.set(id, node);
			const key = selectionKey(
				{ id, ...(node.dataset.pageId ? { pageId: node.dataset.pageId } : {}) },
				pageId,
			);
			let bucket = this.#shapesByKey.get(key);
			if (!bucket) {
				bucket = [];
				this.#shapesByKey.set(key, bucket);
			}
			bucket.push(node);
			if (node.getAttribute('tabindex') === '0') this.#tabStops.add(node);
		}
	}
	/** The shape holding keyboard focus, so a redraw can hand focus to its replacement. */
	#focusedShape(): ShapePlace | null {
		const root = this.viewport.getRootNode() as Document | ShadowRoot;
		const active = root.activeElement;
		const shape =
			active instanceof SVGElement && this.viewport.contains(active)
				? active.closest<SVGGElement>('[data-shape-id]')
				: null;
		return shape ? { shapeId: shape.dataset.shapeId!, pageId: shape.dataset.pageId ?? '' } : null;
	}
	/** Focus the redrawn shape, or the canvas when the shape is gone, so the keyboard stays here. */
	#restoreFocus(focused: ReturnType<PlaceInVersion>): void {
		const shape =
			focused &&
			this.#allShapes.find(
				(node) =>
					node.dataset.shapeId === focused.shapeId &&
					(node.dataset.pageId ?? '') === focused.pageId,
			);
		if (shape) {
			shape.setAttribute('tabindex', '0');
			this.#tabStops.add(shape);
		}
		(shape ?? this.viewport).focus({ preventScroll: true });
	}
	/** Tell assistive technology what each connector joins, from the page's connections. */
	#describeConnectors(page: VisioPage): void {
		if (!page.connectors.length) return;
		const shapes = this.#shapesById;
		const label = (id: string | undefined) =>
			id ? shapes.get(id)?.getAttribute('aria-label') : null;
		const ends = new Map<string, { begin?: string; end?: string }>();
		for (const link of page.connectors) {
			const entry = ends.get(link.fromShapeId) ?? {};
			if (/^Begin/iu.test(link.fromCell)) entry.begin = link.toShapeId;
			else if (/^End/iu.test(link.fromCell)) entry.end = link.toShapeId;
			ends.set(link.fromShapeId, entry);
		}
		for (const [id, { begin, end }] of ends) {
			const from = label(begin);
			const to = label(end);
			if (from && to)
				shapes.get(id)?.setAttribute('aria-description', this.connectorText(from, to));
		}
	}
	/**
	 * Returns true when the page itself was re-rendered. `moved` says where a shape is now when the
	 * drawing is a version with the changes of others, which can have given it another number.
	 */
	render(state: ViewerState, moved?: PlaceInVersion): boolean {
		const page = state.document?.pages[state.pageIndex];
		const doc = this.viewport.ownerDocument;
		const documentChanged = this.#document !== state.document;
		// A background layer may have changed independently, or need a new foreground page
		// number in its fields. Reuse the SVG of an unchanged page that draws by itself.
		const samePaper = page && !page.backgroundPageId && this.#document?.pages[this.#page] === page;
		const changed =
			(documentChanged && !samePaper) ||
			this.#page !== state.pageIndex ||
			this.#layers !== state.layerVisibilityOverrides;
		const focused = changed ? this.#focusedShape() : null;
		this.#document = state.document;
		if (changed) {
			this.#dispose();
			this.#dispose = () => {};
			this.#page = state.pageIndex;
			this.#layers = state.layerVisibilityOverrides;
			this.#warnings = [];
			if (state.document && page) {
				const result = renderValidatedPage(state.document, page, {
					zoomed: true,
					layerVisibilityOverrides: state.layerVisibilityOverrides,
					onWarning: (message) => {
						this.#warnings.push(message);
						this.#showNotes();
					},
				});
				this.#warnings = result.warnings;
				this.#dispose = result.dispose;
				this.viewport.replaceChildren(result.svg);
				this.#indexRenderedShapes(result.svg, page.id);
				this.#describeConnectors(page);
			} else {
				const empty = doc.createElement('div');
				empty.className = 'empty';
				const heading = doc.createElement('strong');
				heading.textContent = 'Open a Visio drawing';
				empty.append(
					heading,
					'Open a Visio drawing or preview a .vsd, .vst or .vdx file from this device.',
				);
				this.viewport.replaceChildren(empty);
				this.#indexRenderedShapes(null, '');
			}
		}
		if (changed || documentChanged) this.#showNotes();
		const svg = this.#svg;
		// Only a new page or zoom resizes: a custom property write restyles every shape.
		if (svg && page && (changed || svg !== this.#sized?.svg || state.zoom !== this.#sized.zoom)) {
			this.#sized = { svg, zoom: state.zoom };
			svg.style.width = `${page.width * 96 * state.zoom}px`;
			svg.style.height = `${page.height * 96 * state.zoom}px`;
			// Viewer-only grid spacing: quarter-inch minor and one-inch major lines.
			svg.style.setProperty('--vv-inch', `${96 * state.zoom}px`);
			// One screen pixel in drawing inches: Visio never draws a line thinner than that, so
			// hairlines and 0.75 pt lines stay visible when zoomed out.
			svg.style.setProperty('--vv-hairline', String(1 / (96 * state.zoom)));
		}
		this.#mark(state, changed);
		if (focused) this.#restoreFocus(moved ? moved(focused) : focused);
		return changed;
	}
	#showNotes(): void {
		const notes = compatibilityNotes(this.#document?.diagnostics ?? [], this.#warnings);
		this.notes.replaceChildren(
			...notes.map((note) => {
				const item = this.viewport.ownerDocument.createElement('li');
				item.textContent = compatibilityText(note);
				return item;
			}),
		);
		this.notesPanel.hidden = !notes.length;
	}
	#mark(state: ViewerState, changed: boolean): void {
		const searchResult = state.search.results[state.search.activeIndex];
		const selection = state.selectedShape;
		if (
			changed ||
			this.#selections !== state.selectedShapes ||
			this.#selection?.id !== selection?.id ||
			this.#selection?.pageId !== selection?.pageId ||
			this.#selection?.name !== selection?.name ||
			(searchResult && searchResult !== this.#revealed)
		) {
			const pageId = state.document?.pages[state.pageIndex]?.id ?? '';
			const nextSelected = new Set<SVGGElement>();
			for (const item of state.selectedShapes) {
				const bucket = this.#shapesByKey.get(selectionKey(item, pageId));
				if (bucket) for (const node of bucket) nextSelected.add(node);
			}
			if (changed) {
				if (selection) this.#tabStops.clear();
				for (const shape of this.#allShapes) {
					const selected = nextSelected.has(shape);
					shape.dataset.selected = String(selected);
					if (
						selected &&
						searchResult &&
						searchResult !== this.#revealed &&
						shape.dataset.shapeId === searchResult.shapeId &&
						shape.dataset.pageId === searchResult.pageId
					) {
						shape.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
						this.#revealed = searchResult;
					}
					if (selection) {
						shape.setAttribute('tabindex', selected ? '0' : '-1');
						if (selected) this.#tabStops.add(shape);
					}
					if (shape.getAttribute('role') === 'button')
						shape.setAttribute('aria-pressed', String(selected));
				}
			} else {
				for (const shape of this.#markedSelected) {
					if (nextSelected.has(shape)) continue;
					shape.dataset.selected = 'false';
					if (shape.getAttribute('role') === 'button') shape.setAttribute('aria-pressed', 'false');
				}
				if (selection) {
					for (const shape of this.#tabStops) {
						if (!nextSelected.has(shape)) shape.setAttribute('tabindex', '-1');
					}
					this.#tabStops.clear();
				}
				for (const shape of nextSelected) {
					if (!this.#markedSelected.has(shape)) {
						shape.dataset.selected = 'true';
						if (shape.getAttribute('role') === 'button') shape.setAttribute('aria-pressed', 'true');
					}
					if (
						searchResult &&
						searchResult !== this.#revealed &&
						shape.dataset.shapeId === searchResult.shapeId &&
						shape.dataset.pageId === searchResult.pageId
					) {
						shape.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
						this.#revealed = searchResult;
					}
					if (selection) {
						shape.setAttribute('tabindex', '0');
						this.#tabStops.add(shape);
					}
				}
			}
			this.#markedSelected = nextSelected;
			const inspected = selectedShape(state.document, selection, state.pageIndex);
			if (inspected !== this.#inspected) {
				this.#inspected = inspected;
				this.inspector
					.querySelector('div')!
					.replaceChildren(...(inspected ? [shapeDetails(inspected)] : []));
			}
			this.#selection = selection ? { ...selection } : null;
			this.#selections = state.selectedShapes;
		}
		if (!searchResult) this.#revealed = undefined;
	}
}
