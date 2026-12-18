import { modalActiveElement } from '../../dialog/focus';
import { RIBBON_CONTROL_ICONS, createRibbonControlIcon } from '../render';
import { RIBBON_ICON_PATHS } from './ribbon-icons';
import { listenForLaunchers, syncLaunchers } from './ribbon-launchers';
import type { RibbonLaunchers } from './ribbon-launchers';

/**
 * Office collapses a ribbon group into one button when the window is too narrow for it:
 * the group keeps its icon and caption, and its commands open in a popup. This controller does
 * the same for any ribbon content row in any binding. It only reads and writes attributes
 * (`data-collapsed`, `data-open`) and one injected face button, so framework-owned markup is
 * never replaced; `ribbon-collapse-css` and `ribbon-group` draw the collapsed look.
 */

export const COLLAPSE_FACE = 'ribbon-collapse';
const FACE_SELECTOR = `[data-pptx-chrome="${COLLAPSE_FACE}"]`;
const DESKTOP_MIN_WIDTH = 768;
const EDITOR_CHROME_ROOT = '[data-pptx-editor-chrome]';

/** Control artwork (24px grid) that stands for each Home group when it is collapsed. */
export const CONTROL_FACE: Readonly<Record<string, string>> = {
	'home.clipboard': 'home.clipboard.paste',
	'home.slides': 'home.slides.newSlide',
	'home.font': 'home.font.bold',
	'home.paragraph': 'home.paragraph.alignLeft',
	'home.editing': 'home.editing.find',
	'home.addIns': 'home.addIns.addIns',
	'home.drawing': 'home.drawing.shapes',
};
/** Shared 20px artwork for the other tabs' groups. */
export const PATH_FACE: Readonly<Record<string, string>> = {
	'insert.slides': 'newSlide',
	'insert.tables': 'table',
	'insert.images': 'image',
	'insert.camera': 'camera',
	'insert.illustrations': 'shapes',
	'insert.forms': 'forms',
	'insert.addIns': 'addIns',
	'insert.links': 'link',
	'insert.comments': 'messagePlus',
	'insert.text': 'textBox',
	'insert.symbols': 'equation',
	'insert.media': 'video',
	'draw.tools': 'pencil',
	'draw.selection': 'cursor',
	'draw.pens': 'penTool',
	'draw.convert': 'shapes',
	'draw.guides': 'ruler',
	'draw.replay': 'play',
	'design.themes': 'palette',
	'design.variants': 'palette',
	'design.customize': 'paint',
	'design.designer': 'lightbulb',
	'transitions.transitionToThisSlide': 'sparkles',
	'animations.animation': 'star',
	'animations.motionPath': 'spline',
	'animations.advancedAnimation': 'sparkles',
	'slideShow.startSlideShow': 'presentation',
	'slideShow.present': 'broadcast',
	'slideShow.setUp': 'settings',
	'slideShow.captions': 'captions',
	'slideShow.monitors': 'monitor',
	'record.record': 'record',
	'record.manage': 'screenRecording',
	'review.proofing': 'spelling',
	'review.language': 'languages',
	'review.comments': 'message',
	'review.compare': 'compare',
	'review.protect': 'lock',
	'review.ink': 'eyeOff',
	'view.presentationViews': 'presentation',
	'view.masterViews': 'layoutGrid',
	'view.show': 'ruler',
	'view.zoom': 'zoomIn',
	'view.color': 'palette',
	'view.colorGrayscale': 'palette',
	'view.window': 'panelRight',
	'view.macros': 'code',
	'tableDesign.tableStyleOptions': 'settings',
	'tableDesign.drawBorders': 'penTool',
	'tableLayout.rowsColumns': 'grid',
	'tableLayout.merge': 'layoutGrid',
	'tableLayout.alignment': 'indent',
	'tableLayout.tableSize': 'maximize',
	'chartDesign.chartLayouts': 'chart',
	'chartDesign.data': 'table',
	'chartDesign.type': 'chart',
	'chartFormat.currentSelection': 'cursor',
	'smartArtDesign.createGraphic': 'shapes',
	'smartArtDesign.layouts': 'layoutGrid',
	'videoFormat.poster': 'image',
	'playback.bookmarks': 'star',
	'playback.editing': 'video',
	'playback.options': 'settings',
	'playback.audioStyles': 'audio',
};

/** Artwork by group name, for the groups every contextual tab repeats (`<tab>.arrange`). */
const FAMILY_FACE: Readonly<Record<string, string>> = {
	clipboard: 'copy',
	preview: 'play',
	timing: 'clock',
	arrange: 'layers',
	size: 'ruler',
	cellSize: 'ruler',
	accessibility: 'accessibility',
	adjust: 'sparkles',
	shapeStyles: 'paint',
	smartArtStyles: 'paint',
	chartStyles: 'paint',
	tableStyles: 'table',
	wordArtStyles: 'wordArt',
	pictureStyles: 'paintbrush',
	insertShapes: 'shapes',
	shapes: 'shapes',
	table: 'table',
	camera: 'camera',
	help: 'help',
	reset: 'reset',
};

/** The 20px artwork a collapsed group shows: its own, its family's, or a neutral stack. */
export function groupFace(id: string): string {
	return PATH_FACE[id] ?? FAMILY_FACE[id.split('.')[1] ?? ''] ?? 'layers';
}

const isGroup = (el: Element): el is HTMLElement => el instanceof HTMLElement;
/** Groups of a contextual tab (anything but the fixed tabs), which collapse by `CONTEXTUAL_PRIORITY`. */
const CONTEXTUAL_FORMAT =
	/^(?!(?:home|insert|draw|design|transitions|animations|slideShow|record|review|view|help)\.)/u;
/** The media and SmartArt Format tabs, whose Adjust and Size fold first (`MEDIA_PRIORITY`). */
const MEDIA_FORMAT = /^(?:videoFormat|audioFormat|smartArtFormat)\./u;
/** Every tab's groups collapse, contextual tabs included: `<tab>.<group>`. */
const COLLAPSING_GROUPS = /^[A-Za-z]+\.[A-Za-z]+$/u;
const MEDIA_PRIORITY: Readonly<Record<string, number>> = {
	adjust: 0,
	size: 0,
	arrange: 1,
	wordArtStyles: 2,
	pictureStyles: 3,
	shapeStyles: 3,
	'audioFormat.size': 4,
};
/**
 * The other contextual tabs (Picture, Shape, Table, Chart and SmartArt Design) fold the wide
 * Arrange row and the single-command groups first, and keep the commands a selection is
 * formatted with (Adjust, Crop in Size, the style and colour galleries) in the row longest.
 */
const CONTEXTUAL_PRIORITY: Readonly<Record<string, number>> = {
	arrange: 0,
	accessibility: 0,
	reset: 0,
	size: 1,
	layouts: 1,
	createGraphic: 1,
	insertShapes: 1,
	wordArtStyles: 2,
	adjust: 3,
	pictureStyles: 3,
	shapeStyles: 3,
	smartArtStyles: 3,
	chartStyles: 3,
	tableStyles: 3,
};

/** Group elements a row owns: outermost only, and only those that take part in layout. */
function groupsOf(content: HTMLElement): HTMLElement[] {
	return [...content.querySelectorAll<HTMLElement>('[data-ribbon-group]')].filter(
		(el) =>
			isGroup(el) &&
			COLLAPSING_GROUPS.test(el.dataset.ribbonGroup ?? '') &&
			el.getBoundingClientRect().width > 0 &&
			el.parentElement?.closest('[data-ribbon-group]') === null,
	);
}

function captionOf(group: HTMLElement): string {
	return (
		group.getAttribute('label') ??
		group.querySelector(':scope > [data-pptx-chrome="ribbon-group-label"]')?.textContent ??
		group.getAttribute('aria-label') ??
		''
	).trim();
}

export function faceIcon(doc: Document, id: string): SVGSVGElement {
	const control = CONTROL_FACE[id];
	if (control && RIBBON_CONTROL_ICONS[control]) {
		return createRibbonControlIcon(doc, control);
	}
	const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
	svg.setAttribute('viewBox', '0 0 20 20');
	svg.setAttribute('fill', 'none');
	svg.setAttribute('stroke', 'currentColor');
	const path = doc.createElementNS(svg.namespaceURI, 'path');
	path.setAttribute('d', RIBBON_ICON_PATHS[groupFace(id)] ?? RIBBON_ICON_PATHS['layers'] ?? '');
	svg.append(path);
	return svg;
}

/** Place a group's popup under its face, kept inside the viewport. */
export function placeCollapsedGroup(group: HTMLElement, face: HTMLElement): void {
	const rect = face.getBoundingClientRect();
	const width =
		group.ownerDocument.documentElement.clientWidth ||
		(group.ownerDocument.defaultView?.innerWidth ?? 1024);
	const popup =
		group.shadowRoot?.querySelector<HTMLElement>('.row') ??
		Array.from(group.children).find(
			(child) =>
				!child.matches(
					`${FACE_SELECTOR}, [data-pptx-chrome="ribbon-group-label"], [data-pptx-chrome="group-launcher"]`,
				),
		);
	group.style.setProperty('--pptx-collapse-x', '8px');
	const popupWidth = popup?.getBoundingClientRect().width ?? 0;
	group.style.setProperty('--pptx-collapse-y', `${Math.round(rect.bottom + 2)}px`);
	group.style.setProperty(
		'--pptx-collapse-x',
		`${Math.round(Math.max(4, Math.min(rect.left, width - popupWidth - 8)))}px`,
	);
}

function ensureFace(group: HTMLElement): void {
	const id = group.dataset.ribbonGroup ?? '';
	if (group.localName === 'pptx-ui-ribbon-group') {
		// The shared group draws its own face in its shadow root.
		if (!group.hasAttribute('icon')) {
			group.setAttribute('icon', groupFace(id));
		}
		return;
	}
	const caption = captionOf(group);
	let face = group.querySelector<HTMLElement>(`:scope > ${FACE_SELECTOR}`);
	if (!face) {
		const doc = group.ownerDocument;
		face = doc.createElement('button');
		face.setAttribute('type', 'button');
		face.dataset.pptxChrome = COLLAPSE_FACE;
		face.setAttribute('aria-haspopup', 'true');
		const label = doc.createElement('span');
		label.className = 'label';
		const chevron = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
		chevron.setAttribute('viewBox', '0 0 10 10');
		chevron.setAttribute('class', 'chev');
		chevron.setAttribute('aria-hidden', 'true');
		const path = doc.createElementNS(chevron.namespaceURI, 'path');
		path.setAttribute('d', 'm1.5 3.5 3.5 3.5 3.5-3.5');
		chevron.append(path);
		face.append(faceIcon(doc, id), label, chevron);
		group.prepend(face);
	}
	face.querySelector('.label')!.textContent = caption;
	face.setAttribute('aria-label', caption);
	face.title = caption;
	face.setAttribute('aria-expanded', String(group.hasAttribute('data-open')));
}

function closeAll(content: HTMLElement): void {
	for (const open of content.querySelectorAll<HTMLElement>('[data-ribbon-group][data-open]')) {
		open.removeAttribute('data-open');
		(
			open.shadowRoot?.querySelector('.face') ?? open.querySelector(`:scope > ${FACE_SELECTOR}`)
		)?.setAttribute('aria-expanded', 'false');
	}
}

/** Collapse groups from the right until the row fits. Returns the groups left collapsed. */
export function reflowRibbon(content: HTMLElement): string[] {
	const active = modalActiveElement(content.ownerDocument);
	let focusedGroup: HTMLElement | null = null;
	for (let node: Node | null = active; node && node !== content;) {
		if (node instanceof HTMLElement && node.hasAttribute('data-ribbon-group')) focusedGroup = node;
		node = node instanceof ShadowRoot ? node.host : node.parentNode;
		if (!node) focusedGroup = null;
	}
	const collapsed = fitRibbon(content);
	if (focusedGroup?.matches('[data-collapsed]:not([data-open])')) {
		const face =
			focusedGroup.shadowRoot?.querySelector<HTMLElement>('button.face') ??
			focusedGroup.querySelector<HTMLElement>(`:scope > ${FACE_SELECTOR}`);
		face?.focus({ preventScroll: true });
	}
	return collapsed;
}

function fitRibbon(content: HTMLElement): string[] {
	const doc = content.ownerDocument;
	closeAll(content);
	for (const collapsed of content.querySelectorAll('[data-ribbon-group][data-collapsed]')) {
		collapsed.removeAttribute('data-collapsed');
	}
	// The collapsed look (`ribbon-collapse-css`) is scoped to the viewer's editor chrome. A toolbar
	// a host composes on its own has no such root, so it keeps scrolling instead of growing
	// unstyled faces.
	if (
		(doc.defaultView?.innerWidth ?? DESKTOP_MIN_WIDTH) < DESKTOP_MIN_WIDTH ||
		!content.closest(EDITOR_CHROME_ROOT)
	) {
		return [];
	}
	const overflows = () => content.scrollWidth - content.clientWidth > 1;
	const collapsed: string[] = [];
	for (const scalable of content.querySelectorAll<HTMLElement>('[data-ribbon-scalable]')) {
		setScale(scalable, 'large');
	}
	limitStrips(content, null);
	if (!overflows()) {
		return collapsed;
	}
	// Least important first (`data-ribbon-priority`, ties right to left); a group with no
	// priority keeps the original right-to-left order.
	const order = groupsOf(content)
		.map((group, index) => ({ group, index }))
		.sort((a, b) => priorityOf(a.group) - priorityOf(b.group) || b.index - a.index)
		.map(({ group }) => group);
	const collapse = (group: HTMLElement): void => {
		setScale(group, 'large');
		ensureFace(group);
		group.setAttribute('data-collapsed', '');
		collapsed.push(group.dataset.ribbonGroup ?? '');
	};
	const scalable = order.filter((item) => item.hasAttribute('data-ribbon-scalable'));
	/** Once the row fits, give size back to the most important groups while it still does. */
	const refine = (): string[] => {
		const steps: RibbonScale[] = ['large', 'small', 'icons'];
		for (let changed = true; changed;) {
			changed = false;
			for (const group of [...scalable].reverse()) {
				const current = steps.indexOf((group.dataset.scale as RibbonScale | undefined) ?? 'large');
				if (group.hasAttribute('data-collapsed') || current <= 0) {
					continue;
				}
				setScale(group, steps[current - 1]!);
				if (overflows()) {
					setScale(group, steps[current]!);
				} else {
					changed = true;
				}
			}
		}
		return collapsed;
	};
	// Groups that hold nothing runnable go first, before a working group loses its large buttons.
	for (const group of order.filter((item) => item.hasAttribute('data-ribbon-collapse-first'))) {
		collapse(group);
		if (!overflows()) {
			return refine();
		}
	}
	// Office shrinks the in-ribbon galleries to fewer tiles before it folds a working group.
	for (const width of STRIP_WIDTHS) {
		limitStrips(content, width);
		if (!overflows()) {
			return refine();
		}
	}
	// Office's scaling: every scalable group steps large, small with labels, small icons only.
	for (const scale of ['small', 'icons'] as const) {
		for (const group of scalable) {
			if (!group.hasAttribute('data-collapsed')) {
				setScale(group, scale);
				if (!overflows()) {
					return refine();
				}
			}
		}
	}
	for (const group of order) {
		if (!group.hasAttribute('data-collapsed')) {
			collapse(group);
			if (!overflows()) {
				break;
			}
		}
	}
	return refine();
}

/** Widths an in-ribbon gallery strip steps down through before groups fold (px). */
const STRIP_WIDTHS = [360, 240, 160] as const;

/** Cap every in-ribbon gallery strip in `content` (the custom properties inherit into shadow roots). */
function limitStrips(content: HTMLElement, width: number | null): void {
	if (width === null) {
		content.style.removeProperty('--office-ribbon-strip-max');
		content.style.removeProperty('--office-ribbon-strip-overflow');
		return;
	}
	content.style.setProperty('--office-ribbon-strip-max', `${width}px`);
	content.style.setProperty('--office-ribbon-strip-overflow', 'clip');
}

type RibbonScale = 'large' | 'small' | 'icons';
function priorityOf(group: HTMLElement): number {
	const id = group.dataset.ribbonGroup ?? '';
	const family = id.split('.')[1] ?? '';
	return Number(
		group.dataset.ribbonPriority ??
			(CONTEXTUAL_FORMAT.test(id)
				? MEDIA_FORMAT.test(id)
					? (MEDIA_PRIORITY[id] ?? MEDIA_PRIORITY[family])
					: CONTEXTUAL_PRIORITY[family]
				: undefined) ??
			0,
	);
}

/** Groups that can shrink expose `setRibbonScale`; the attribute drives their stylesheet. */
function setScale(group: HTMLElement, scale: RibbonScale): void {
	const current = (group.dataset.scale as RibbonScale | undefined) ?? 'large';
	if (current === scale) {
		return;
	}
	if (scale === 'large') {
		delete group.dataset.scale;
	} else {
		group.dataset.scale = scale;
	}
	(group as HTMLElement & { setRibbonScale?: (scale: RibbonScale) => void }).setRibbonScale?.(
		scale,
	);
}

export interface RibbonRowOptions {
	/** Corner dialog-launcher buttons, keyed by group id. */
	launchers?: RibbonLaunchers;
}

/** Keep `content` collapsing as its width, tab and children change. Returns a disposer. */
export function attachRibbonOverflow(
	content: HTMLElement,
	options: RibbonRowOptions = {},
): () => void {
	const doc = content.ownerDocument;
	const view = doc.defaultView;
	let frame = 0;
	let forced = false;
	let lastWidth = -1;
	/** `force`: the set of groups changed (a tab switch), so even an open popup must be rebuilt. */
	const schedule = (force = false) => {
		forced ||= force;
		if (frame || !view) {
			return;
		}
		frame = view.requestAnimationFrame(() => {
			frame = 0;
			const rebuild = forced;
			forced = false;
			// An open popup survives incidental relayout; only a width change or new groups close it.
			if (
				!rebuild &&
				lastWidth === content.clientWidth &&
				content.querySelector('[data-ribbon-group][data-open]')
			) {
				return;
			}
			observer?.disconnect();
			lastWidth = content.clientWidth;
			reflowRibbon(content);
			// A scalable group can grow later (labels arrive, a font loads): watch it as well.
			for (const scalable of content.querySelectorAll('[data-ribbon-scalable]')) {
				resize?.observe(scalable);
			}
			if (options.launchers) {
				syncLaunchers(content, options.launchers);
			}
			observer?.observe(content, { childList: true, subtree: true });
			// A face or a label can finish rendering after the pass measured it: check once more
			// next frame and, if the row still overflows, fit it again with the settled sizes.
			if (verifications < 2 && content.scrollWidth - content.clientWidth > 1) {
				verifications += 1;
				schedule(true);
			} else if (content.scrollWidth - content.clientWidth <= 1) {
				verifications = 0;
			}
		});
	};
	let verifications = 0;
	/** Menus rendered inside an open popup must not close it; only added or removed groups matter. */
	const touchesGroup = (record: MutationRecord) =>
		[...record.addedNodes, ...record.removedNodes].some(
			(node) =>
				node instanceof Element &&
				(node.matches('[data-ribbon-group]') || node.querySelector('[data-ribbon-group]') !== null),
		);
	const observer =
		typeof MutationObserver === 'undefined'
			? undefined
			: new MutationObserver((records) => schedule(records.some(touchesGroup)));
	const resize =
		typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(() => schedule());
	observer?.observe(content, { childList: true, subtree: true });
	resize?.observe(content);
	const onWindowResize = () => schedule();
	view?.addEventListener('resize', onWindowResize);

	const toggleGroup = (group: HTMLElement, face: HTMLElement | null) => {
		if (!face || !content.contains(group) || !group.hasAttribute('data-collapsed')) {
			return;
		}
		const open = !group.hasAttribute('data-open');
		closeAll(content);
		if (open) {
			group.setAttribute('data-open', '');
			placeCollapsedGroup(group, face);
			face.setAttribute('aria-expanded', 'true');
		}
	};
	const toggle = (event: Event) => {
		const face = (event.target as Element | null)?.closest?.<HTMLElement>(FACE_SELECTOR) ?? null;
		const group = face?.closest<HTMLElement>('[data-ribbon-group]');
		if (face && group) {
			toggleGroup(group, face);
		}
	};
	/** The shared group draws its face in its own shadow root and reports the press. */
	const toggleShared = (event: Event) => {
		const group = (event.target as Element | null)?.closest?.<HTMLElement>('[data-ribbon-group]');
		if (group) {
			toggleGroup(group, group.shadowRoot?.querySelector<HTMLElement>('.face') ?? null);
		}
	};
	const outside = (event: Event) => {
		const open = content.querySelector<HTMLElement>('[data-ribbon-group][data-open]');
		if (open && !event.composedPath().includes(open)) {
			closeAll(content);
		}
	};
	const escape = (event: KeyboardEvent) => {
		const open = content.querySelector<HTMLElement>('[data-ribbon-group][data-open]');
		if (event.key === 'Escape' && open) {
			event.stopPropagation();
			closeAll(content);
			(
				open.shadowRoot?.querySelector<HTMLElement>('.face') ??
				open.querySelector<HTMLElement>(FACE_SELECTOR)
			)?.focus();
		}
	};
	/** A command ends the popup; a control that opens its own menu keeps it. */
	const afterCommand = (event: Event) => {
		const open = content.querySelector<HTMLElement>('[data-ribbon-group][data-open]');
		const path = event.composedPath();
		const button = path.find(
			(node): node is HTMLButtonElement => node instanceof HTMLButtonElement,
		);
		if (
			open &&
			path.includes(open) &&
			button &&
			!button.matches(`${FACE_SELECTOR}, .face, [aria-haspopup], [aria-expanded]`)
		) {
			const face =
				open.shadowRoot?.querySelector<HTMLElement>('.face') ??
				open.querySelector<HTMLElement>(FACE_SELECTOR);
			face?.focus();
			closeAll(content);
		}
	};
	content.addEventListener('click', toggle);
	content.addEventListener('ribbon-collapse-toggle', toggleShared);
	content.addEventListener('click', afterCommand, true);
	content.addEventListener('keydown', escape);
	doc.addEventListener('pointerdown', outside, true);
	const stopLaunchers = options.launchers
		? listenForLaunchers(content, options.launchers)
		: undefined;
	schedule(true);

	return () => {
		stopLaunchers?.();
		observer?.disconnect();
		resize?.disconnect();
		view?.removeEventListener('resize', onWindowResize);
		view?.cancelAnimationFrame(frame);
		content.removeEventListener('click', toggle);
		content.removeEventListener('ribbon-collapse-toggle', toggleShared);
		content.removeEventListener('click', afterCommand, true);
		content.removeEventListener('keydown', escape);
		doc.removeEventListener('pointerdown', outside, true);
		closeAll(content);
		for (const collapsed of content.querySelectorAll('[data-ribbon-group][data-collapsed]')) {
			collapsed.removeAttribute('data-collapsed');
		}
		for (const scalable of content.querySelectorAll<HTMLElement>('[data-ribbon-scalable]')) {
			setScale(scalable, 'large');
		}
	};
}
