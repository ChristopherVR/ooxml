/**
 * What the editor shows around the canvas while the rest of a long deck parses: a line with the
 * progress, and the ribbon groups and inspector cards that change deck-wide parts made inert.
 * Every binding tags that markup with the same ids (`render/customization/ribbon-control-ids`),
 * so one DOM pass serves all of them. Loaded with the progressive open session.
 *
 * @module loader/progressive-chrome
 */
import type { Translator } from '../i18n/translator';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import type { IncompleteDeckCopyResult } from './incomplete-deck-copy';
import type { RibbonControlId, RibbonGroupId } from '../render/customization/ribbon-control-ids';

/** Tabs whose every group works on the whole deck. */
const WAITING_TABS = ['design', 'record'] as const;
const WAITING_GROUPS: readonly RibbonGroupId[] = [
	'home.slides',
	'home.addIns',
	'insert.slides',
	'insert.camera',
	'insert.addIns',
	'slideShow.setUp',
	'slideShow.captions',
	'review.accessibility',
	'review.compare',
	'review.protect',
	'view.masterViews',
];
const WAITING_CONTROLS: readonly RibbonControlId[] = [
	'home.editing.replace',
	'insert.text.headerFooter',
	'insert.text.dateTime',
	'insert.text.slideNumber',
];
const SELECTOR = [
	...WAITING_TABS.map((tab) => `[data-ribbon-group^="${tab}."]`),
	...WAITING_GROUPS.map((id) => `[data-ribbon-group="${id}"]`),
	...WAITING_CONTROLS.map((id) => `[data-ribbon-control="${id}"]`),
	'[data-pptx-inspector-card]',
].join(',');

/**
 * Attach to a viewer's root; it removes itself once the load has finished or failed. When the user
 * had edited the deck that failed, the held commands stay held and a notice says that the deck is
 * incomplete, with a button that runs `copy`.
 */
export function attachProgressiveChrome(
	root: HTMLElement,
	controller: ProgressiveDeckController,
	t: Translator,
	copy: () => Promise<IncompleteDeckCopyResult | undefined>,
): () => void {
	const doc = root.ownerDocument;
	const held = new Map<HTMLElement, string>();
	const hold = () => {
		for (const element of root.querySelectorAll<HTMLElement>(SELECTOR)) {
			if (held.has(element) || element.inert) continue;
			held.set(element, element.style.opacity);
			element.inert = true;
			element.style.opacity = '0.45';
		}
	};

	const line = doc.createElement('div');
	line.dataset.pptxLoadingSlides = '';
	line.style.cssText =
		'position:absolute;left:50%;bottom:40px;transform:translateX(-50%);z-index:30;' +
		'max-width:calc(100% - 24px);padding:6px 12px;border-radius:4px;font-size:12px;' +
		'pointer-events:none;color:var(--office-text,#242424);' +
		'background:var(--office-surface,#fff);border:1px solid var(--office-border,#d1d1d1)';
	const count = doc.createElement('div');
	// The number changes many times a second; only the notice below is announced.
	count.setAttribute('aria-hidden', 'true');
	const notice = doc.createElement('div');
	notice.setAttribute('role', 'status');
	line.append(count, notice);

	const incomplete = (): void => {
		line.dataset.pptxDeckIncomplete = '';
		line.style.pointerEvents = 'auto';
		line.style.borderColor = 'var(--office-danger,#c50f1f)';
		line.setAttribute('role', 'alert');
		count.removeAttribute('aria-hidden');
		const button = doc.createElement('button');
		button.type = 'button';
		button.textContent = t('pptx.viewer.deckIncompleteCopy');
		button.style.cssText =
			'margin:6px 0;padding:4px 10px;border-radius:4px;font:inherit;cursor:pointer;' +
			'color:inherit;background:transparent;border:1px solid currentColor';
		button.addEventListener('click', () => {
			button.disabled = true;
			notice.textContent = '';
			void copy()
				.then(
					(saved) =>
						saved
							? t('pptx.viewer.deckIncompleteCopied', {
									name: saved.fileName,
									slides: saved.slides,
								})
							: t('pptx.viewer.deckIncompleteCopyFailed'),
					(error: unknown) => {
						console.error('[pptx-viewer] The copy of the loaded slides failed:', error);
						return t('pptx.viewer.deckIncompleteCopyFailed');
					},
				)
				.then((text) => {
					button.disabled = false;
					notice.textContent = text;
				});
		});
		line.insertBefore(button, notice);
	};

	let kept = false;
	let seenRefused = 0;
	let detached = false;
	const detach = () => {
		if (detached) return;
		detached = true;
		observer.disconnect();
		unsubscribe();
		line.remove();
		for (const [element, opacity] of held) {
			element.inert = false;
			element.style.opacity = opacity;
		}
		held.clear();
	};
	const show = () => {
		const state = controller.getSnapshot();
		const { parsed, total, queued, refused, complete, failed } = state;
		if (complete || (failed && !state.kept)) {
			detach();
			return;
		}
		if (state.kept) {
			if (!kept) {
				kept = true;
				count.textContent = t('pptx.viewer.deckIncomplete', { loaded: parsed, total });
				notice.textContent = '';
				incomplete();
			} else if (refused > seenRefused) {
				notice.textContent = t('pptx.viewer.deckIncompleteRefused');
			}
			seenRefused = refused;
			return;
		}
		count.textContent = t('pptx.viewer.loadingSlides', { loaded: parsed, total });
		const text =
			queued > 0
				? t('pptx.viewer.loadingSlidesQueued')
				: refused > 0
					? t('pptx.viewer.loadingSlidesRefused')
					: '';
		if (notice.textContent !== text) notice.textContent = text;
	};
	const observer = new MutationObserver(() => {
		// The binding swapped its whole subtree (the loading screen for the editor).
		if (line.parentNode !== root) root.append(line);
		hold();
	});
	const unsubscribe = controller.subscribe(show);
	root.append(line);
	observer.observe(root, { childList: true, subtree: true });
	hold();
	show();
	return detach;
}
