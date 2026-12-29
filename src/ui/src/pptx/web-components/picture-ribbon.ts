import { html } from 'lit';
import { isDirectPicture, resetPicturePatch } from 'ooxml-core/pptx';
import type { PptxImageLikeElement } from 'ooxml-core/pptx';
import { OfficeElement, controlStyles } from '../../base';
import { defineElement } from '../../registry';
import { insertDialogText } from '../../dialog/insert-dialog-frame';
import { canInteractWithElement } from '../render/element-locks';
import { quarterTurnPatch } from '../render/ribbon-drawing-arrange';
import { definePptxRibbonCommand } from './office-aliases';
import { canEditPicture, canProcessPictureRaster, isVectorPicture } from './picture-ribbon-state';
import type { PictureRibbonState, PictureStripGroup } from './picture-ribbon-state';
import css from './picture-ribbon.css?raw';

const COMMANDS = {
	'picture-adjust': [
		['adjust.removeBackground', 'removeBackground', 'Remove Background', 'crop'],
		['adjust.compress', 'compress', 'Compress Pictures', 'image'],
		['adjust.changePicture', 'changePicture', 'Change Picture', 'image'],
		['adjust.resetPicture', 'resetPicture', 'Reset Picture', 'reset'],
		['adjust.resetSize', 'resetSize', 'Reset Picture & Size', 'reset'],
	],
	'picture-styles': [
		['pictureStyles.border', 'border', 'Picture Border', 'pencil'],
		['pictureStyles.layout', 'layout', 'Picture Layout', 'layout'],
	],
	'picture-accessibility': [['accessibility.altText', 'altText', 'Alt Text', 'accessibility']],
	'picture-arrange': [
		['arrange.rotateRight', 'rotateRight', 'Rotate Right 90°', 'rotate-right'],
		['arrange.rotateLeft', 'rotateLeft', 'Rotate Left 90°', 'rotate-left'],
		['arrange.selectionPane', 'selectionPane', 'Selection Pane', 'list'],
	],
} as const;

type PictureCommand = (typeof COMMANDS)[PictureStripGroup][number][1];
export type PictureDialogCommand =
	| Extract<
			PictureCommand,
			'removeBackground' | 'compress' | 'changePicture' | 'resetSize' | 'border' | 'layout'
	  >
	| 'resetPicture';

export interface PictureDialogContext {
	host: HTMLElement;
	picture: PptxImageLikeElement;
	state: () => PictureRibbonState | undefined;
	text: (key: string, fallback: string) => string;
	signal: AbortSignal;
	cancel: () => void;
}

export interface PptxPictureRibbonElement extends HTMLElement {
	family: PictureStripGroup;
	state: PictureRibbonState | undefined;
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-picture-ribbon': PptxPictureRibbonElement;
	}
}

export function definePptxPictureRibbon(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-picture-ribbon')) return;
	definePptxRibbonCommand(registry);
	class PictureRibbon extends OfficeElement implements PptxPictureRibbonElement {
		static override styles = controlStyles(css);
		static override properties = {
			family: { type: String, noAccessor: true },
			state: { attribute: false, noAccessor: true },
		};

		private controls = new Map<PictureCommand, HTMLElement>();
		private group: PictureStripGroup = 'picture-adjust';
		private model: PictureRibbonState | undefined;
		private active: AbortController | undefined;
		private focused: HTMLElement | null = null;

		set family(value: PictureStripGroup) {
			this.group = Object.hasOwn(COMMANDS, value) ? value : 'picture-adjust';
			this.updateControls();
		}
		get family() {
			return this.group;
		}
		set state(value: PictureRibbonState | undefined) {
			if (this.active && !value?.editable) this.active.abort();
			this.model = value;
			this.updateControls();
		}
		get state() {
			return this.model;
		}

		override disconnectedCallback() {
			super.disconnectedCallback();
			this.active?.abort();
		}

		protected override willUpdate(): void {
			if (!this.detachedFirstRender) this.syncControls();
		}

		private updateControls(): void {
			// A binding can populate the light DOM before it connects the ribbon.
			if (this.hasUpdated) this.requestUpdate();
			else this.syncControls();
		}

		private syncControls(): void {
			// The ribbon group treats a full-height inline control as a column beside
			// its stacked dropdown galleries.
			const mode = this.group === 'picture-adjust' || this.group === 'picture-styles';
			if (mode && this.getAttribute('mode') !== 'inline') this.setAttribute('mode', 'inline');
			else if (!mode && this.hasAttribute('mode')) this.removeAttribute('mode');
			const commands = COMMANDS[this.group];
			for (const [action, control] of this.controls) {
				if (commands.some(([, command]) => command === action)) continue;
				control.remove();
				this.controls.delete(action);
			}
			for (const [id, action, label, icon] of commands) {
				let button = this.controls.get(action);
				if (!button) {
					button = this.ownerDocument.createElement('pptx-ui-ribbon-command');
					button.setAttribute('data-ribbon-control', 'pictureFormat.' + id);
					button.setAttribute('icon', icon);
					button.setAttribute('compact', '');
					button.addEventListener('command-request', () => this.run(action));
					this.controls.set(action, button);
					this.append(button);
				}
				const text = this.label('pptx.pictureFormat.' + action, label);
				const reason = this.reason(action);
				button.setAttribute('label', text);
				button.setAttribute('title', reason ?? text);
				button.toggleAttribute('disabled', Boolean(reason));
				// Arrange is a compact group of small icon buttons (the name stays the tooltip).
				button.toggleAttribute('icon-only', this.group === 'picture-arrange');
			}
		}

		protected override render() {
			// Ribbon visibility rules query the light DOM for command IDs.
			return html`<slot></slot>`;
		}

		private label(key: string, fallback: string): string {
			return insertDialogText(this.model?.translate, key, fallback);
		}

		private reason(action: PictureCommand): string | undefined {
			const state = this.model;
			if (action === 'layout' && (!state?.slides || !state.updateSlides))
				return this.label(
					'pptx.pictureFormat.layoutUnavailable',
					'Picture layouts cannot be created from a selection yet.',
				);
			const picture = state?.element;
			if (action === 'altText' && isDirectPicture(picture) && state?.altText) return;
			if (action === 'selectionPane' && state?.selectionPane) return;
			if (
				!state?.editable ||
				!isDirectPicture(picture) ||
				!canEditPicture(picture) ||
				action === 'altText' ||
				action === 'selectionPane'
			) {
				return this.label('pptx.pictureFormat.unavailable', 'Select an editable picture.');
			}
			if (this.active) return this.label('pptx.pictureFormat.processing', 'Processing picture…');
			if (
				((action === 'rotateRight' || action === 'rotateLeft') &&
					!canInteractWithElement(picture, 'rotate')) ||
				(action === 'resetSize' && !canInteractWithElement(picture, 'resize')) ||
				((action === 'resetSize' || action === 'resetPicture') &&
					(!canInteractWithElement(picture, 'crop') ||
						(picture.cropShape && !canInteractWithElement(picture, 'changeShapeType'))))
			) {
				return this.label('pptx.pictureFormat.unavailable', 'Select an editable picture.');
			}
			if (
				(action === 'removeBackground' || action === 'compress' || action === 'resetSize') &&
				// Compress leaves a vector picture as it is; it can still do the others of the deck.
				((!(action === 'compress' && isVectorPicture(picture)) &&
					!canProcessPictureRaster(
						picture,
						action === 'resetSize' && !picture.imageEffects?.backgroundRemoval,
					)) ||
					typeof Worker !== 'function' ||
					typeof OffscreenCanvas !== 'function')
			) {
				return this.label(
					'pptx.pictureFormat.rasterOnly',
					'Requires a local PNG, JPEG, GIF, TIFF, WebP or BMP picture and browser support for picture processing.',
				);
			}
			if (
				(action === 'removeBackground' || action === 'resetPicture' || action === 'resetSize') &&
				picture.imageEffects?.backgroundRemoval &&
				!picture.originalPictureData &&
				!picture.originalPicturePath
			) {
				return this.label(
					'pptx.pictureFormat.originalUnavailable',
					'The original picture is unavailable.',
				);
			}
		}

		private run(action: PictureCommand): void {
			if (this.reason(action)) return;
			const state = this.model;
			const picture = state?.element;
			if (!state || !isDirectPicture(picture)) return;
			if (action === 'altText') {
				state.altText?.('picture');
				return;
			}
			if (action === 'selectionPane') {
				state.selectionPane?.();
				return;
			}
			if (action === 'rotateRight' || action === 'rotateLeft') {
				state.patch(picture.id, quarterTurnPatch(picture, action === 'rotateRight'));
				return;
			}
			if (action === 'resetPicture' && !picture.imageEffects?.backgroundRemoval) {
				state.patch(picture.id, resetPicturePatch(picture));
				return;
			}
			const controller = new AbortController();
			this.active = controller;
			this.focused = this.controls.get(action)?.shadowRoot?.querySelector('button') ?? null;
			controller.signal.addEventListener(
				'abort',
				() => {
					this.active = undefined;
					this.requestUpdate();
					const focused = this.focused;
					queueMicrotask(() => focused?.focus());
					this.focused = null;
				},
				{ once: true },
			);
			this.requestUpdate();
			const context: PictureDialogContext = {
				host: this,
				picture,
				state: () => this.model,
				text: (key, fallback) => this.label(key, fallback),
				signal: controller.signal,
				cancel: () => controller.abort(),
			};
			void import('./picture-dialogs').then(
				({ runPictureDialog }) => {
					if (!context.signal.aborted) runPictureDialog(action, context);
				},
				() => controller.abort(),
			);
		}
	}
	defineElement(registry, 'pptx-ui-picture-ribbon', PictureRibbon);
}
