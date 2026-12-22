// The marking surface of Remove Background, for every Office type: the picture with its background
// taken off, and strokes (pointer or keyboard) that say what to keep and what to remove. The host
// brings the dialog around it, its strings and the code that draws a result (PowerPoint in a
// worker, Word on the page).
import type { PictureBackgroundRemoval, PictureMark } from 'ooxml-core/drawingml';
import type { RemovedPicture } from './picture-raster';
import { MAX_PICTURE_MARKS, type PictureMarks } from './picture-segmentation';

export interface PictureRemovalStrings {
	picturePreview: string;
	markKeep: string;
	markRemove: string;
	markInstructions: string;
	markLimit: string;
}

export interface PictureRemovalHost {
	doc: Document;
	strings: PictureRemovalStrings;
	/** Marks of an earlier removal that is being changed. */
	marks?: Pick<PictureBackgroundRemoval, 'foregroundMarks' | 'backgroundMarks'> | undefined;
	signal: AbortSignal;
	remove(marks: PictureMarks, preview: boolean): Promise<RemovedPicture>;
	/** Whether the result on screen can be applied. */
	ready(ready: boolean): void;
	status(text: string): void;
	fail(): void;
}

/** The marking buttons, drawn with the shared tokens: the surface sits in dialogs of several products. */
const MARK_CSS = `.office-picture-marks:not([hidden]) { display: flex; gap: 8px; flex-wrap: wrap; }
.office-picture-marks button { min-height: 30px; padding: 0 14px; font: inherit; cursor: pointer;
	border: 1px solid var(--office-border, #c8c6c4); border-radius: var(--office-radius, 4px);
	background: var(--office-surface, #fff); color: var(--office-foreground, #242424); }
.office-picture-marks button:hover { background: var(--office-selected, #e5e7eb); }
.office-picture-marks button[aria-pressed='true'] { border-color: var(--office-accent, #0f6cbd);
	background: var(--office-selected, #e5e7eb); }
.office-picture-marks button:focus-visible { outline: 2px solid var(--office-ring, #0f6cbd); outline-offset: 1px; }
@media (forced-colors: active) {
	.office-picture-marks button[aria-pressed='true'] { forced-color-adjust: none; border-color: Highlight;
		background: Highlight; color: HighlightText; }
}`;

const limit = (value: number) => Math.max(0, Math.min(1, value));
type Point = readonly [number, number];

let serial = 0;

export function createPictureRemoval(host: PictureRemovalHost) {
	const { doc, strings, signal } = host;
	const pictureArea = doc.createElement('button');
	pictureArea.type = 'button';
	pictureArea.style.cssText =
		'position:relative;display:block;max-width:100%;width:max-content;padding:0;border:0;touch-action:none;cursor:crosshair;background:var(--office-surface-muted, #dfdfdf)';
	pictureArea.setAttribute('aria-label', strings.picturePreview);
	pictureArea.hidden = true;
	const image = doc.createElement('img');
	image.alt = '';
	image.draggable = false;
	image.style.cssText = 'display:block;max-width:min(100%, calc(100vw - 80px));max-height:55vh';
	const marquee = doc.createElement('span');
	marquee.dataset.pptxRemovalMarquee = '';
	marquee.setAttribute('aria-hidden', 'true');
	marquee.style.cssText =
		'position:absolute;border:1px dashed var(--office-ring,#0078d4);pointer-events:none';
	const cursor = doc.createElement('span');
	cursor.style.cssText =
		'position:absolute;width:12px;height:12px;border:2px solid white;outline:1px solid black;border-radius:50%;transform:translate(-50%,-50%);pointer-events:none';
	cursor.hidden = true;
	pictureArea.append(image, marquee, cursor);
	const marks = {
		foreground: (host.marks?.foregroundMarks ?? []).slice(0, MAX_PICTURE_MARKS),
		background: (host.marks?.backgroundMarks ?? []).slice(0, MAX_PICTURE_MARKS),
	};
	let mode: keyof typeof marks = 'foreground';
	let point: Point = [0.5, 0.5];
	let start: Point | undefined;
	let url: string | undefined;
	let busy = true;
	const options = doc.createElement('div');
	const foreground = doc.createElement('button');
	const background = doc.createElement('button');
	foreground.type = background.type = 'button';
	foreground.textContent = strings.markKeep;
	background.textContent = strings.markRemove;
	const style = doc.createElement('style');
	style.textContent = MARK_CSS;
	options.className = 'office-picture-marks';
	options.append(style, foreground, background);
	const choose = (value: typeof mode) => {
		mode = value;
		foreground.setAttribute('aria-pressed', String(value === 'foreground'));
		background.setAttribute('aria-pressed', String(value === 'background'));
	};
	choose(mode);
	foreground.addEventListener('click', () => choose('foreground'));
	background.addEventListener('click', () => choose('background'));
	const help = doc.createElement('p');
	help.id = `office-picture-mark-instructions-${++serial}`;
	help.textContent = strings.markInstructions;
	pictureArea.setAttribute('aria-describedby', help.id);
	function mark(from: Point, to: Point): void {
		if (busy) return;
		if (marks.foreground.length + marks.background.length >= MAX_PICTURE_MARKS) {
			host.status(strings.markLimit);
			return;
		}
		const stroke: PictureMark = { x1: from[0], y1: from[1], x2: to[0], y2: to[1] };
		marks[mode].push(stroke);
		void preview().catch(host.fail);
	}
	function pointer(event: PointerEvent): Point {
		const bounds = pictureArea.getBoundingClientRect();
		return [
			limit((event.clientX - bounds.left) / bounds.width),
			limit((event.clientY - bounds.top) / bounds.height),
		];
	}
	pictureArea.addEventListener('pointerdown', (event) => {
		if (!busy && event.isPrimary && event.button === 0) {
			start = pointer(event);
			pictureArea.setPointerCapture(event.pointerId);
		}
	});
	pictureArea.addEventListener('pointerup', (event) => {
		if (start) mark(start, pointer(event));
		start = undefined;
	});
	pictureArea.addEventListener('pointercancel', () => {
		start = undefined;
	});
	pictureArea.addEventListener('focus', () => moveCursor(point));
	pictureArea.addEventListener('blur', () => {
		cursor.hidden = true;
	});
	pictureArea.addEventListener('keydown', (event) => {
		const step = event.shiftKey ? 0.1 : 0.02;
		switch (event.key) {
			case 'ArrowLeft':
				moveCursor([point[0] - step, point[1]]);
				break;
			case 'ArrowRight':
				moveCursor([point[0] + step, point[1]]);
				break;
			case 'ArrowUp':
				moveCursor([point[0], point[1] - step]);
				break;
			case 'ArrowDown':
				moveCursor([point[0], point[1] + step]);
				break;
			case ' ':
			case 'Enter':
				mark(point, point);
				break;
			default:
				return;
		}
		event.preventDefault();
	});
	function moveCursor(next: Point): void {
		point = [limit(next[0]), limit(next[1])];
		cursor.style.left = `${point[0] * 100}%`;
		cursor.style.top = `${point[1] * 100}%`;
		cursor.hidden = false;
	}
	signal.addEventListener('abort', () => url && URL.revokeObjectURL(url), { once: true });

	async function run(asPreview: boolean): Promise<RemovedPicture> {
		busy = true;
		host.ready(false);
		const result = await host.remove(marks, asPreview);
		signal.throwIfAborted();
		return result;
	}
	/** Draws the picture with the present marks. */
	async function preview(): Promise<void> {
		const { image: drawn, removal } = await run(true);
		if (url) URL.revokeObjectURL(url);
		url = URL.createObjectURL(drawn);
		image.src = url;
		const { top, right, bottom, left } = removal;
		marquee.style.inset = [top, 1 - right, 1 - bottom, left]
			.map((edge) => `${limit(edge) * 100}%`)
			.join(' ');
		pictureArea.hidden = false;
		host.status('');
		busy = false;
		host.ready(true);
	}
	return {
		nodes: [options, help, pictureArea] as const,
		get busy() {
			return busy;
		},
		preview,
		/** The full-size result with the present marks; the surface takes no more of them. */
		finish: () => run(false),
	};
}
