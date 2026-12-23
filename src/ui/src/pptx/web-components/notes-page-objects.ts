/**
 * The frames over the notes page in View > Notes Page: select an object, move and size it with the
 * pointer or the arrow keys, delete it, and type in a text box. Every finished step
 * reports the slide's `notesShapes` once.
 */
import type { PageFrame, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { RESIZE_HANDLES } from '../render/element-interaction';
import type { ResizeHandleId } from '../render/element-interaction';
import { computeMoveFrame, computeResizeFrame } from '../render/editor-gesture-frames';
import type { NotesPageLayout } from '../render/notes/notes-page';
import {
	addNotesPageTextBox,
	clampNotesPageFrame,
	notesPageObjects,
	placeNotesPageObject,
	removeNotesPageObject,
	setNotesPageText,
} from '../render/notes/notes-page-objects';
import type { NotesPageObject } from '../render/notes/notes-page-objects';

const STEP = 8;
const FIXED_TEXT = 'pptx.notes.fixedTextBox';
const EDGES = ['top', 'right', 'bottom', 'left'] as const;
const NO_SNAP = {
	snapToGrid: false,
	gridSize: 0,
	snapToShape: false,
	siblings: [],
	excludeIds: new Set<string>(),
	guides: [],
};

interface Gesture {
	object: NotesPageObject;
	handle: ResizeHandleId | undefined;
	pointerId: number;
	x: number;
	y: number;
	frame: PageFrame;
}

export interface NotesPageObjectsDeps {
	layer: HTMLElement;
	text(key: string): string;
	/** Screen pixels per page pixel. */
	scale(): number;
	change(slide: PptxSlide, notesShapes: PptxElement[]): void;
	/** Tell the reader something; an empty text takes it away. */
	notify(message: string): void;
	/** Where the focus goes when the object that had it is gone. */
	focusNotes(): void;
}

const same = (a: PageFrame, b: PageFrame) =>
	a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height;

function place(node: HTMLElement, frame: PageFrame): void {
	node.style.left = `${frame.x}px`;
	node.style.top = `${frame.y}px`;
	node.style.width = `${frame.width}px`;
	node.style.height = `${frame.height}px`;
}

export class NotesPageObjects {
	readonly #nodes = new Map<string, HTMLElement>();
	#objects: NotesPageObject[] = [];
	#slide: PptxSlide | undefined;
	#layout: NotesPageLayout | undefined;
	#gesture: Gesture | undefined;
	/** A text box just added: open it for typing once the host has taken it over. */
	#opening: string | undefined;

	constructor(private readonly deps: NotesPageObjectsDeps) {
		const { layer } = deps;
		layer.addEventListener('pointerdown', this.#pointerDown);
		layer.addEventListener('pointermove', this.#pointerMove);
		layer.addEventListener('pointerup', this.#pointerUp);
		layer.addEventListener('pointercancel', () => this.cancel());
		layer.addEventListener('keydown', this.#keyDown);
		layer.addEventListener('dblclick', (event) => this.#edit(this.#objectAt(event)));
	}

	/** Show the objects of a slide; `undefined` when nothing can be edited. */
	update(slide: PptxSlide | undefined, layout: NotesPageLayout | undefined): void {
		if (this.#slide?.id !== slide?.id) {
			this.#gesture = undefined;
			// What is typed belongs to the slide before.
			this.commit();
			this.deps.notify('');
		}
		this.#slide = slide;
		this.#layout = layout;
		this.#objects = slide && layout ? notesPageObjects(slide, layout) : [];
		const { layer } = this.deps;
		const focused = (layer.getRootNode() as ShadowRoot).activeElement;
		const gone = new Set(this.#nodes.keys());
		let after: Element | null = null;
		for (const object of this.#objects) {
			gone.delete(object.id);
			let node = this.#nodes.get(object.id);
			if (!node) {
				node = this.#create(object);
				this.#nodes.set(object.id, node);
			}
			// Moving a node in the page takes its focus away: only when the order really changed.
			if (node.previousElementSibling !== after || !node.parentNode) {
				layer.insertBefore(node, after ? after.nextSibling : layer.firstChild);
			}
			after = node;
			node.setAttribute('aria-label', this.#label(object));
			// Next to a name, a title is what a screen reader reads as the description.
			if (object.isFixedText) node.title = this.deps.text(FIXED_TEXT);
			else node.removeAttribute('title');
			if (this.#gesture?.object.id !== object.id) place(node, object.frame);
		}
		for (const id of gone) {
			const node = this.#nodes.get(id)!;
			const hadFocus = node.contains(focused);
			this.#nodes.delete(id);
			if (this.#gesture?.object.id === id) this.#gesture = undefined;
			node.remove();
			if (hadFocus && slide) this.deps.focusNotes();
		}
		const opening = this.#objects.find(({ id }) => id === this.#opening);
		if (opening) {
			this.#opening = undefined;
			this.#edit(opening);
		}
	}

	addTextBox(): void {
		if (!this.#slide || !this.#layout) return;
		const { shapes, id } = addNotesPageTextBox(this.#slide, this.#layout.size);
		this.#opening = id;
		this.deps.change(this.#slide, shapes);
	}

	/** Give up a drag, or finish typing in a text box. False when neither is going on. */
	cancel(): boolean {
		if (this.#gesture) {
			const { object } = this.#gesture;
			this.#gesture = undefined;
			const node = this.#nodes.get(object.id);
			if (node) place(node, object.frame);
			return true;
		}
		const typing = this.deps.layer.querySelector('textarea');
		if (!typing) return false;
		typing.parentElement?.focus();
		return true;
	}

	/** Report text still being typed. */
	commit(): void {
		this.deps.layer.querySelector('textarea')?.blur();
	}

	#label({ kind, label }: NotesPageObject): string {
		if (kind === 'slide') return this.deps.text('pptx.master.notesMasterSlideImage');
		return kind === 'notes' ? this.deps.text('pptx.notes.speakerNotes') : label;
	}

	#create({ id, kind }: NotesPageObject): HTMLElement {
		const document = this.deps.layer.ownerDocument;
		const node = document.createElement('div');
		node.className = 'object';
		node.dataset.id = id;
		node.dataset.kind = kind;
		node.tabIndex = 0;
		node.setAttribute('role', 'group');
		// The notes are typed inside their frame, so only its edges take the pointer.
		for (const edge of kind === 'notes' ? EDGES : []) {
			const strip = document.createElement('i');
			strip.dataset.edge = edge;
			node.append(strip);
		}
		for (const handle of RESIZE_HANDLES) {
			if (kind === 'slide' && handle.length === 1) continue;
			const grip = document.createElement('b');
			grip.dataset.handle = handle;
			node.append(grip);
		}
		return node;
	}

	#objectAt(event: Event): NotesPageObject | undefined {
		const id = (event.target as Element).closest<HTMLElement>('.object')?.dataset.id;
		return this.#objects.find((object) => object.id === id);
	}

	#finish(object: NotesPageObject, next: PageFrame): void {
		const { x, y, width, height } = next;
		const frame = this.#layout && clampNotesPageFrame({ x, y, width, height }, this.#layout.size);
		const node = this.#nodes.get(object.id);
		if (!frame || !node || !this.#slide) return;
		place(node, frame);
		if (!same(frame, object.frame)) {
			this.deps.change(this.#slide, placeNotesPageObject(this.#slide, object.id, frame));
		}
	}

	#pointerDown = (event: PointerEvent): void => {
		const target = event.target as HTMLElement;
		const object = this.#objectAt(event);
		if (!object || event.button !== 0 || this.#gesture || target.tagName === 'TEXTAREA') return;
		event.preventDefault();
		const node = this.#nodes.get(object.id)!;
		node.focus({ preventScroll: true });
		node.setPointerCapture?.(event.pointerId);
		this.#gesture = {
			object,
			handle: target.dataset.handle as ResizeHandleId | undefined,
			pointerId: event.pointerId,
			x: event.clientX,
			y: event.clientY,
			frame: object.frame,
		};
	};

	#pointerMove = (event: PointerEvent): void => {
		const gesture = this.#gesture;
		if (gesture?.pointerId !== event.pointerId) return;
		const { object, handle } = gesture;
		const dx = event.clientX - gesture.x;
		const dy = event.clientY - gesture.y;
		const scale = this.deps.scale();
		gesture.frame = handle
			? computeResizeFrame(object.id, object.frame, handle, dx, dy, {
					scale,
					lockAspect: object.kind === 'slide' || event.shiftKey,
					gridSize: null,
				})
			: computeMoveFrame(object.id, object.frame, dx, dy, { ...NO_SNAP, scale })[0];
		place(this.#nodes.get(object.id)!, gesture.frame);
	};

	#pointerUp = (event: PointerEvent): void => {
		const gesture = this.#gesture;
		if (gesture?.pointerId !== event.pointerId) return;
		this.#gesture = undefined;
		this.#finish(gesture.object, gesture.frame);
	};

	#keyDown = (event: KeyboardEvent): void => {
		const node = event.target as HTMLElement;
		const object = this.#objectAt(event);
		if (!object || node.tagName === 'TEXTAREA') return;
		if (event.key === 'Enter' && (object.text !== undefined || object.isFixedText)) {
			event.preventDefault();
			this.#edit(object);
			return;
		}
		if (event.key === 'Delete' || event.key === 'Backspace') {
			event.preventDefault();
			if (object.kind === 'object' && this.#slide) {
				this.deps.change(this.#slide, removeNotesPageObject(this.#slide, object.id));
			}
			return;
		}
		const x = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
		const y = Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp');
		if ((!x && !y) || event.altKey) return;
		event.preventDefault();
		const step = event.ctrlKey || event.metaKey ? 1 : STEP;
		const { frame } = object;
		if (!event.shiftKey) {
			this.#finish(object, { ...frame, x: frame.x + x * step, y: frame.y + y * step });
			return;
		}
		const width = frame.width + x * step;
		const height = frame.height + y * step;
		const ratio = frame.width / frame.height;
		// The slide picture keeps its shape.
		this.#finish(object, {
			...frame,
			width: object.kind === 'slide' && y ? height * ratio : width,
			height: object.kind === 'slide' && x ? width / ratio : height,
		});
	};

	/** Type in a text box; one left empty goes away. */
	#edit(object: NotesPageObject | undefined): void {
		const node = object && this.#nodes.get(object.id);
		this.deps.notify(object?.isFixedText ? this.deps.text(FIXED_TEXT) : '');
		if (!node || object.text === undefined || node.querySelector('textarea')) return;
		const { id, text, fontSize } = object;
		const isAdded = !this.#slide?.notesShapes?.find((shape) => shape.id === id)?.rawXml;
		const field = node.ownerDocument.createElement('textarea');
		field.value = text;
		if (fontSize) field.style.fontSize = `${fontSize}px`;
		field.setAttribute('aria-label', this.deps.text('pptx.ribbon.textBox'));
		field.addEventListener(
			'blur',
			() => {
				field.remove();
				if (!this.#slide) return;
				// An empty box of the file that nobody typed in stays.
				if (field.value === text && !isAdded) return;
				if (!field.value.trim())
					this.deps.change(this.#slide, removeNotesPageObject(this.#slide, id));
				else if (field.value !== text) {
					this.deps.change(this.#slide, setNotesPageText(this.#slide, id, field.value));
				}
			},
			{ once: true },
		);
		node.append(field);
		field.focus({ preventScroll: true });
	}
}
