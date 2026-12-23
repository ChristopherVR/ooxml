import { defineElement } from '../../registry';
import { defineGallery } from '../../ribbon/gallery';
import type { OfficeGalleryItem, OfficeGalleryState } from '../../ribbon/gallery';
import { LiveTiles, type LiveTile } from '../../ribbon/live-tiles';
import { getIcon, paintIcon, registerIcon } from '../../icons';

import {
	createRibbonControlIcon,
	galleryItemLabel,
	galleryItemTitle,
	inlineGalleryItems,
	RIBBON_CONTROL_ICONS,
} from '../render';
import type { RibbonGalleryDescriptor, RibbonGalleryItem } from '../render';
import type { TableDrawToolSession } from '../dom/table-draw-tool';
import { loadForCommand, loadOnDemand, onDemand } from '../on-demand-loader';
import { attachControlStyles } from './control-styles';
import { bridgeCss } from './office-token-bridge';
import { attachRibbonGalleryStyles } from './ribbon-gallery-styles';
import { RIBBON_ICON_PATHS } from './ribbon-icons';
import { alertNoticeDialog } from '../render/viewer-dialogs';

export type GalleryTranslate = (
	key: string,
	params?: Readonly<Record<string, string | number>>,
) => string;
export type RibbonGalleryPickEvent = CustomEvent<{
	gallery: string;
	itemId: string;
	/**
	 * The context menu entry chosen on the tile (Background Styles: `all` or `selected`), or the
	 * `#rrggbb` a footer command that asks for a colour brought (More Colors, Eyedropper), or the
	 * data URL of the picture one asked for.
	 */
	action?: string;
}>;
/** A previewable gallery's tile is hovered or keyboard-focused (`gallery-preview`). */
export type RibbonGalleryPreviewEvent = CustomEvent<{ gallery: string; itemId: string }>;
/** The preview stopped (`gallery-preview-end`): leave, close or pick. */
export type RibbonGalleryPreviewEndEvent = CustomEvent<{ gallery: string }>;
export interface PptxUiRibbonGalleryElement extends HTMLElement {
	/** The dropdown or More button; a panel (`mode="panel"`) has none. */
	readonly trigger: HTMLButtonElement;
	readonly popup: HTMLElement;
	descriptor: RibbonGalleryDescriptor | undefined;
	translateLabel: GalleryTranslate;
	disabled: boolean;
	open: boolean;
	close(): void;
}
declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-ribbon-gallery': PptxUiRibbonGalleryElement;
	}
}

/** A translated caption, or the English fallback when the dictionary misses the key. */
function caption(t: GalleryTranslate, key: string, fallback: string): string {
	const translated = t(key);
	return translated && translated !== key ? translated : fallback;
}

/** A pptx descriptor (catalogue keys, raw command path) resolved into the shared gallery state. */
export function officeGalleryState(
	descriptor: RibbonGalleryDescriptor,
	t: GalleryTranslate,
): OfficeGalleryState {
	const label = caption(t, descriptor.labelKey, descriptor.label);
	const more = t('pptx.gallery.more', { name: label });
	const item = (entry: RibbonGalleryItem): OfficeGalleryItem => ({
		id: entry.id,
		label: galleryItemLabel(entry, t),
		...(entry.titleKey && { title: galleryItemTitle(entry, t) }),
		applied: entry.applied,
		preview: entry.previewSvg,
		...(entry.actions && {
			actions: entry.actions.map((action) => ({
				id: action.id,
				label: caption(t, action.labelKey, action.label),
			})),
		}),
	});
	const command = descriptor.command;
	const commandHint = command?.hintKey
		? caption(t, command.hintKey, command.hint ?? label)
		: undefined;
	if (command) {
		registerIcon(`pptx:gallery-${descriptor.id}`, command.iconPath);
	}
	return {
		id: descriptor.id,
		label,
		moreLabel: more === 'pptx.gallery.more' ? `More ${label}` : more,
		disabled: descriptor.disabled,
		disabledReason: descriptor.disabledReason ?? (descriptor.disabled ? commandHint : undefined),
		command: command
			? {
					icon: `pptx:gallery-${descriptor.id}`,
					large: command.large,
					hint: commandHint ?? label,
					...(command.pressed !== undefined && { pressed: command.pressed }),
				}
			: undefined,
		sections: descriptor.sections.map((section) => ({
			title: section.titleKey ? caption(t, section.titleKey, section.title ?? '') : section.title,
			...(section.list && { list: true }),
			columns: section.columns,
			tileWidth: section.tileWidth,
			tileHeight: section.tileHeight,
			items: section.items.map(item),
		})),
		inline: inlineGalleryItems(descriptor).map(item),
		preview: descriptor.previewable === true,
		footer: descriptor.footer?.map((action) => ({
			id: action.id,
			label: caption(t, action.labelKey, action.label),
			...(action.input && { input: action.input }),
			...(action.value && { value: action.value }),
			...(action.maxBytes !== undefined && { maxBytes: action.maxBytes }),
		})),
	};
}

interface RunningTool {
	name: string;
	session?: TableDrawToolSession | undefined;
}

interface SharedGallery extends HTMLElement {
	open: boolean;
	readonly trigger: HTMLButtonElement;
	triggerIcon(): Element | null;
	attributeChangedCallback(): void;
	connectedCallback(): void;
	disconnectedCallback(): void;
	requestUpdate(): void;
}

/**
 * `pptx-ui-ribbon-gallery`: the shared `office-ui-gallery` under its published pptx contract.
 * Hosts set `descriptor` (and `translateLabel`); `gallery-pick` `{ gallery, itemId }` and the
 * `data-ribbon-gallery`, `data-ribbon-gallery-popup`, `data-gallery-item` and
 * `data-pptx-compact` hooks stay. The trigger keeps the pptx ribbon artwork.
 */
export function definePptxRibbonGallery(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-ribbon-gallery')) {
		return;
	}
	defineGallery(registry);
	const Base = registry.get('office-ui-gallery') as unknown as (new () => SharedGallery) & {
		observedAttributes: string[];
	};
	const setShared = Object.getOwnPropertyDescriptor(Base.prototype, 'state')!.set!;
	class PptxRibbonGallery extends Base {
		static pickEvent = 'gallery-pick';
		static previewEvent = 'gallery-preview';
		static previewEndEvent = 'gallery-preview-end';
		static triggerAttribute = 'data-ribbon-gallery';
		static popupAttribute = 'data-ribbon-gallery-popup';
		static itemAttribute = 'data-gallery-item';
		static compactAttribute = 'data-pptx-compact';
		static override get observedAttributes(): string[] {
			return [...Base.observedAttributes, 'data-ribbon-control'];
		}
		#descriptor: RibbonGalleryDescriptor | undefined;
		#t: GalleryTranslate = (key) => key;
		constructor() {
			super();
			if (this.shadowRoot) {
				attachControlStyles(this.shadowRoot, bridgeCss('pptx-ui-ribbon-gallery'));
			}
			this.addEventListener('office-gallery-picture-refused', (event) => {
				const { maxBytes } = (event as CustomEvent<{ maxBytes?: number }>).detail;
				const size = ((maxBytes ?? 0) / 1024 / 1024).toFixed(1);
				void alertNoticeDialog(this.#t('pptx.gallery.pictureRefused', { size }), {
					t: this.#t,
					host: this,
				});
			});
		}
		get descriptor(): RibbonGalleryDescriptor | undefined {
			return this.#descriptor;
		}
		set descriptor(value: RibbonGalleryDescriptor | undefined) {
			this.#descriptor = value;
			this.#watch();
			this.#runTool();
			this.#sync();
			// Lazily loaded content: swap in the rebuilt descriptor unless the host set another since.
			void value?.ready?.then((next) => {
				if (next && this.#descriptor === value) {
					this.#descriptor = next;
					this.#sync();
				}
			});
		}
		get translateLabel(): GalleryTranslate {
			return this.#t;
		}
		set translateLabel(value: GalleryTranslate) {
			this.#t = value;
			this.#sync();
		}
		override connectedCallback(): void {
			attachRibbonGalleryStyles(this.ownerDocument);
			super.connectedCallback();
			if (!this.#unwatch && this.#descriptor?.live) {
				// It changed while the element was away: show it as it is now.
				this.descriptor = this.#descriptor.live.rebuild();
			}
		}
		override disconnectedCallback(): void {
			super.disconnectedCallback();
			this.#live.stop();
			this.#unwatch?.();
			this.#unwatch = undefined;
			this.#loading?.abort();
			this.#descriptor?.command?.canvasTool?.end();
			this.#stopTool();
		}
		readonly #live = new LiveTiles(() => this.requestUpdate());
		#livePreview(id: string) {
			for (const { items } of this.#descriptor?.sections ?? []) {
				const item = items.find((entry) => entry.id === id);
				if (item) return item.livePreview;
			}
			return undefined;
		}
		/** Overrides the shared gallery's hook: a tile's own drawing, once it is made. */
		liveMarkup(item: OfficeGalleryItem): string | undefined {
			return this.#live.svg(this.#livePreview(item.id));
		}
		/** Overrides the shared gallery's hook: draw the tiles on screen while the panel shows them. */
		tilesRendered(): void {
			const panel = this.querySelector(this.open ? '.popup' : ':scope > .gallery-panel');
			const live = this.#descriptor?.sections.some(({ items }) =>
				items.some((item) => item.livePreview),
			);
			if (!panel || !live || !this.isConnected) {
				this.#live.stop();
				return;
			}
			const tiles: LiveTile[] = [];
			for (const element of panel.querySelectorAll('[data-gallery-item]')) {
				const draw = this.#livePreview(element.getAttribute('data-gallery-item') ?? '');
				if (draw) tiles.push({ element, draw });
			}
			this.#live.show(tiles);
		}
		#loading: AbortController | undefined;
		/** Load the commands that are not in the page yet, offering Retry when that fails. */
		async #load() {
			this.#loading?.abort();
			const { signal } = (this.#loading = new AbortController());
			const code = await loadForCommand(loadOnDemand, {
				host: this,
				title: this.#descriptor
					? caption(this.#t, this.#descriptor.labelKey, this.#descriptor.label)
					: '',
				translate: (key) => this.#t(key),
				signal,
			});
			return { code, wanted: !signal.aborted };
		}
		override get open(): boolean {
			return super.open;
		}
		override set open(value: boolean) {
			const pending = value && !this.#descriptor?.disabled && this.#descriptor?.onDemand;
			if (!pending) {
				super.open = value;
			} else if (onDemand()) {
				this.descriptor = pending();
				super.open = true;
			} else {
				void this.#load().then(({ code, wanted }) => {
					if (code && wanted) this.open = true;
				});
			}
		}
		#unwatch: (() => void) | undefined;
		/** Follow the viewer state a live descriptor shows (the Draw Borders pen). */
		#watch(): void {
			this.#unwatch?.();
			this.#unwatch = undefined;
			const live = this.#descriptor?.live;
			if (!live) {
				return;
			}
			this.#unwatch = live.subscribe(() => {
				if (this.#descriptor?.live === live) {
					this.descriptor = live.rebuild();
				}
			});
		}
		#tool: RunningTool | undefined;
		#stopTool(): void {
			if (this.#tool && !this.#tool.session) this.#loading?.abort();
			this.#tool?.session?.stop();
			this.#tool = undefined;
		}
		/** Run the slide tool a pressed Draw Table or Eraser asks for, and stop it when it is off. */
		#runTool(): void {
			const wanted = this.#descriptor?.disabled ? undefined : this.#descriptor?.command?.canvasTool;
			if (!wanted || !this.isConnected) {
				if (!wanted) this.#stopTool();
				return;
			}
			if (this.#tool?.name === wanted.tool) {
				if (this.#tool.session) this.#tool.session.color = wanted.color;
				return;
			}
			this.#stopTool();
			const run: RunningTool = { name: wanted.tool };
			this.#tool = run;
			const start = (code: NonNullable<ReturnType<typeof onDemand>>) => {
				run.session = code.startTableDrawTool({
					anchor: this,
					tool: wanted.tool,
					color: this.#descriptor?.command?.canvasTool?.color ?? wanted.color,
					onStroke: (stroke) => {
						this.dispatchEvent(
							new CustomEvent('gallery-pick', {
								detail: {
									gallery: this.#descriptor?.id ?? '',
									itemId: 'stroke',
									action: JSON.stringify(stroke),
								},
								bubbles: true,
								composed: true,
							}),
						);
					},
					onEnd: () => this.#descriptor?.command?.canvasTool?.end(),
				});
			};
			const ready = onDemand();
			if (ready) {
				start(ready);
				return;
			}
			void this.#load().then(({ code }) => {
				if (this.#tool !== run) return;
				if (code) start(code);
				// The button must not stay pressed without a tool.
				else this.#descriptor?.command?.canvasTool?.end();
			});
		}
		/** The ribbon control's own artwork when it has one, else the named pptx glyph. */
		override triggerIcon(): Element | null {
			const doc = this.ownerDocument;
			const controlId = this.getAttribute('data-ribbon-control');
			if (!this.#descriptor?.command && controlId && RIBBON_CONTROL_ICONS[controlId]) {
				const svg = createRibbonControlIcon(doc, controlId);
				svg.setAttribute('aria-hidden', 'true');
				return svg;
			}
			if (this.#descriptor?.command) {
				return super.triggerIcon();
			}
			const name = this.getAttribute('icon') ?? 'palette';
			const svg = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
			svg.setAttribute('aria-hidden', 'true');
			const icon = `pptx:${RIBBON_ICON_PATHS[name] ? name : 'palette'}`;
			if (!getIcon(icon)) {
				registerIcon(icon, RIBBON_ICON_PATHS[name] ?? RIBBON_ICON_PATHS.palette ?? '');
			}
			paintIcon(svg, icon);
			return svg;
		}
		#sync(): void {
			setShared.call(
				this,
				this.#descriptor ? officeGalleryState(this.#descriptor, this.#t) : undefined,
			);
			// The shared element mounts its view only once connected; pptx hosts (vanilla builds
			// the whole ribbon detached) populate and query galleries before insertion. A panel
			// (`mode="panel"`) has no trigger: its root is the tile panel itself.
			const trigger = this.trigger as HTMLButtonElement | null;
			const view = trigger ? trigger.parentElement : this.querySelector('.gallery-panel');
			if (this.#descriptor && !this.isConnected && view && view.parentElement !== this) {
				this.append(view);
			}
		}
	}
	defineElement(
		registry,
		'pptx-ui-ribbon-gallery',
		PptxRibbonGallery as unknown as CustomElementConstructor,
	);
}
