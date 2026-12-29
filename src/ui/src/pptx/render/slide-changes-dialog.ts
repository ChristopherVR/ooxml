/**
 * Review > Show Changes: the slides of a shared presentation that others changed since the person
 * at the screen saw them, for every binding. It follows the list while it is open; picking a slide
 * closes it and goes there.
 *
 * @module render/slide-changes-dialog
 */
import { defineDialog, type OfficeUiDialog } from '../../dialog/dialog';
import type { SlideChange, SlideChangesController } from './controller/slide-changes-controller';

export interface SlideChangesDialogInput {
	/** The editor: the dialog goes into it, so it has its theme. */
	root: HTMLElement;
	translate(key: string, params?: Record<string, string | number>): string;
	changes: Pick<SlideChangesController, 'getSnapshot' | 'subscribe' | 'markAllRead'>;
	goToSlide(slideIndex: number): void;
}

const CSS = `
  .pptx-slide-changes ul { margin: 0; padding: 0; list-style: none; max-height: 50vh; overflow: auto; }
  .pptx-slide-changes li button {
    display: block; width: 100%; padding: 6px 8px; margin: 0 0 4px; text-align: start;
    font: inherit; color: inherit; background: transparent; cursor: pointer;
    border: 1px solid var(--office-border, #c8c6c4); border-radius: 4px;
  }
  .pptx-slide-changes li button:hover { background: var(--office-hover, rgb(127 127 127 / 16%)); }
  .pptx-slide-changes strong, .pptx-slide-changes small { display: block; }
  .pptx-slide-changes p { margin: 8px 0 0; }
`;

const PART_KEYS = {
	objects: 'pptx.slideChanges.objects',
	notes: 'pptx.slideChanges.notes',
	settings: 'pptx.slideChanges.settings',
} as const;

/** Opens it. Returns what closes it. */
export function openSlideChangesDialog(input: SlideChangesDialogInput): () => void {
	const { root, translate: t, changes } = input;
	const doc = root.ownerDocument;
	defineDialog(doc.defaultView?.customElements);
	const dialog = doc.createElement('office-ui-dialog') as OfficeUiDialog;
	dialog.style.setProperty('z-index', '1201');
	dialog.heading = t('pptx.slideChanges.title');
	dialog.closeLabel = t('pptx.common.close');
	const el = <K extends keyof HTMLElementTagNameMap>(tag: K, text = '') => {
		const node = doc.createElement(tag);
		if (text) node.textContent = text;
		return node;
	};
	const body = el('div');
	body.className = 'pptx-slide-changes';
	const style = el('style', CSS);
	const list = el('ul');
	const empty = el('p', t('pptx.slideChanges.none'));
	empty.setAttribute('role', 'status');
	body.append(style, list, empty, el('p', t('pptx.slideChanges.note')));
	dialog.append(body);

	const describe = ({ isNew, parts, author }: SlideChange): string =>
		[
			...(isNew ? [t('pptx.slideChanges.newSlide')] : parts.map((part) => t(PART_KEYS[part]))),
			...(author ? [t('pptx.slideChanges.by', { name: author })] : []),
		].join(' · ');
	const render = (): void => {
		const entries = changes.getSnapshot()?.entries ?? [];
		list.replaceChildren(
			...entries.map((change) => {
				const button = el('button');
				button.type = 'button';
				button.dataset['pptxSlideChange'] = String(change.index);
				button.append(
					el('strong', t('pptx.slideChanges.slide', { number: change.index + 1 })),
					el('small', describe(change)),
				);
				button.addEventListener('click', () => {
					close();
					input.goToSlide(change.index);
				});
				const item = el('li');
				item.append(button);
				return item;
			}),
		);
		empty.hidden = entries.length > 0;
	};
	const stop = changes.subscribe(render);
	const close = (): void => {
		stop();
		dialog.remove();
	};
	dialog.addEventListener('office-dialog-close', (event) => {
		if (!event.defaultPrevented) queueMicrotask(close);
	});
	render();
	root.append(dialog);
	dialog.show();
	return close;
}
