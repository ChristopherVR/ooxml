/**
 * The pointer half of Draw Table and Eraser: while it runs, a drag on the slide draws a line
 * instead of selecting, and each finished stroke over a table is handed on in fractions of that
 * table. With Draw Table, a rectangle dragged where no table is becomes a new one. Escape drops the
 * stroke in progress, or ends the tool.
 *
 * It listens on the editor root in the capture phase, so no binding needs to know about it.
 */
import type {
	TableRectAction,
	TableStrokeAction,
} from '../render/ribbon-galleries/table-draw-galleries';

export interface TableDrawToolOptions {
	/** An element inside the editor (the ribbon button). */
	anchor: Element;
	tool: 'draw' | 'erase';
	/** The pen's colour, for the line that follows the pointer. */
	color: string;
	onStroke: (stroke: TableStrokeAction | TableRectAction) => void;
	onEnd: () => void;
}

export interface TableDrawToolSession {
	color: string;
	stop(): void;
}

const EDITOR = '[data-pptx-editor-chrome]';
const VIEWPORT = '[data-pptx-viewport]';
const STAGE = `${VIEWPORT} [aria-roledescription="slide"]`;
/** Screen px within which a stroke is on a line of the table. */
const SNAP_PX = 6;
/** A rectangle with a shorter side than this is a slip of the pointer, not a table. */
const MIN_TABLE_PX = 8;
const SVG = 'http://www.w3.org/2000/svg';
/** What the page would do with the same press; the tool takes them all. */
const SWALLOWED = ['mousedown', 'mouseup', 'click', 'dblclick', 'touchstart'] as const;

interface Point {
	x: number;
	y: number;
}

function tablesOn(stage: Element): Array<{ id: string; table: HTMLTableElement }> {
	const found: Array<{ id: string; table: HTMLTableElement }> = [];
	for (const table of stage.querySelectorAll('table')) {
		const id = table.closest<HTMLElement>('[data-element-id]')?.dataset.elementId;
		if (id) found.push({ id, table });
	}
	return found;
}

function strokeOver(stage: Element, from: Point, to: Point): TableStrokeAction | undefined {
	const inside = (box: DOMRect, { x, y }: Point) =>
		x >= box.left - SNAP_PX &&
		x <= box.right + SNAP_PX &&
		y >= box.top - SNAP_PX &&
		y <= box.bottom + SNAP_PX;
	const middle = { x: (from.x + to.x) / 2, y: (from.y + to.y) / 2 };
	// The topmost table is the last one drawn.
	const hit = tablesOn(stage)
		.map((entry) => ({ ...entry, box: entry.table.getBoundingClientRect() }))
		.filter(({ box }) => [from, middle, to].some((point) => inside(box, point)))
		.at(-1);
	if (!hit || !(hit.box.width > 0) || !(hit.box.height > 0)) return undefined;
	const { box, table, id } = hit;
	const x = (value: number) => (value - box.left) / box.width;
	const y = (value: number) => (value - box.top) / box.height;
	const rows = [...table.rows].map((row) => y(row.getBoundingClientRect().bottom));
	return {
		elementId: id,
		stroke: [x(from.x), y(from.y), x(to.x), y(to.y)],
		rows: [0, ...rows.slice(0, -1), 1],
		snap: [SNAP_PX / box.width, SNAP_PX / box.height],
	};
}

/** The rectangle between two points, kept on the slide. */
function rectOn(stage: Element, from: Point, to: Point): TableRectAction | undefined {
	const box = stage.getBoundingClientRect();
	const clamp = (value: number, limit: number) => Math.min(Math.max(value, 0), limit);
	const xs = [from.x, to.x].map((x) => clamp(x - box.left, box.width)).sort((a, b) => a - b);
	const ys = [from.y, to.y].map((y) => clamp(y - box.top, box.height)).sort((a, b) => a - b);
	const rect = [xs[0]!, ys[0]!, xs[1]! - xs[0]!, ys[1]! - ys[0]!];
	if (rect[2]! < MIN_TABLE_PX || rect[3]! < MIN_TABLE_PX) return undefined;
	const tables = tablesOn(stage).map(({ id, table }) => [id, table.getBoundingClientRect().width]);
	return { rect, tables: Object.fromEntries(tables) };
}

export function startTableDrawTool(
	options: TableDrawToolOptions,
): TableDrawToolSession | undefined {
	const { anchor, tool, onStroke, onEnd } = options;
	const root = anchor.closest<HTMLElement>(EDITOR);
	const doc = anchor.ownerDocument;
	const view = doc.defaultView;
	if (!root || !view) return undefined;
	const abort = new AbortController();
	const { signal } = abort;
	let from: Point | undefined;
	let pointer = -1;
	let preview: SVGSVGElement | undefined;

	const session: TableDrawToolSession = {
		color: options.color,
		stop() {
			abort.abort();
			drop();
			style.remove();
			root.removeAttribute('data-pptx-table-tool');
		},
	};
	const drop = () => {
		from = undefined;
		pointer = -1;
		preview?.remove();
		preview = undefined;
	};
	const take = (event: Event) => {
		event.preventDefault();
		event.stopImmediatePropagation();
	};
	const onSlide = (event: Event) =>
		event.target instanceof view.Element && event.target.closest(VIEWPORT) !== null;
	const draw = (to: Point) => {
		if (!from) return;
		if (!preview) {
			preview = doc.createElementNS(SVG, 'svg');
			preview.setAttribute('aria-hidden', 'true');
			preview.style.cssText =
				'position:fixed;inset:0;width:100vw;height:100vh;pointer-events:none;z-index:2147483000';
			const line = doc.createElementNS(SVG, 'line');
			line.setAttribute('stroke-width', '2');
			line.setAttribute('stroke', tool === 'erase' ? '#d13438' : session.color);
			if (tool === 'erase') line.setAttribute('stroke-dasharray', '4 3');
			const rect = doc.createElementNS(SVG, 'rect');
			rect.setAttribute('fill', 'none');
			rect.setAttribute('stroke-width', '2');
			rect.setAttribute('stroke', session.color);
			preview.append(line, rect);
			doc.body.append(preview);
		}
		const line = preview.firstElementChild!;
		const outline = preview.lastElementChild!;
		const stage = tool === 'draw' ? root.querySelector(STAGE) : null;
		const drawsTable = !!stage && !strokeOver(stage, from, to) && !!rectOn(stage, from, to);
		(line as SVGElement).style.display = drawsTable ? 'none' : '';
		(outline as SVGElement).style.display = drawsTable ? '' : 'none';
		for (const [name, value] of [
			['x', Math.min(from.x, to.x)],
			['y', Math.min(from.y, to.y)],
			['width', Math.abs(to.x - from.x)],
			['height', Math.abs(to.y - from.y)],
		] as const) {
			outline.setAttribute(name, String(value));
		}
		for (const [name, value] of [
			['x1', from.x],
			['y1', from.y],
			['x2', to.x],
			['y2', to.y],
		] as const) {
			line.setAttribute(name, String(value));
		}
	};

	const style = doc.createElement('style');
	style.textContent = `[data-pptx-table-tool] ${VIEWPORT}, [data-pptx-table-tool] ${VIEWPORT} * { cursor: crosshair !important; }`;
	doc.head.append(style);
	root.setAttribute('data-pptx-table-tool', tool);

	const capture = { capture: true, signal };
	root.addEventListener(
		'pointerdown',
		(event) => {
			if (!onSlide(event) || event.button !== 0 || pointer !== -1) return;
			take(event);
			pointer = event.pointerId;
			from = { x: event.clientX, y: event.clientY };
		},
		capture,
	);
	for (const type of SWALLOWED) {
		root.addEventListener(type, (event) => onSlide(event) && take(event), {
			...capture,
			passive: false,
		});
	}
	view.addEventListener(
		'pointermove',
		(event) => {
			if (event.pointerId !== pointer) return;
			take(event);
			draw({ x: event.clientX, y: event.clientY });
		},
		capture,
	);
	view.addEventListener(
		'pointerup',
		(event) => {
			if (event.pointerId !== pointer) return;
			take(event);
			const start = from;
			drop();
			const stage = root.querySelector(STAGE);
			if (!start || !stage) return;
			const end = { x: event.clientX, y: event.clientY };
			const stroke =
				strokeOver(stage, start, end) ?? (tool === 'draw' ? rectOn(stage, start, end) : undefined);
			if (stroke) onStroke(stroke);
		},
		capture,
	);
	view.addEventListener('pointercancel', (event) => event.pointerId === pointer && drop(), capture);
	view.addEventListener(
		'keydown',
		(event) => {
			if (event.key !== 'Escape') return;
			take(event);
			if (from) drop();
			else onEnd();
		},
		capture,
	);
	return session;
}
