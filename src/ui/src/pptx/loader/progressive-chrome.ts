/**
 * What the editor shows around the canvas while the rest of a long deck parses: a line with the
 * progress and the commands that wait, with a button to take them back. The ribbon groups that
 * change deck-wide parts are greyed and answered by `progressive-commands`; the inspector cards
 * that do are inert. Every binding tags that markup with the same ids (`render/customization/ribbon-control-ids`),
 * so one DOM pass serves all of them. Loaded with the progressive open session.
 *
 * @module loader/progressive-chrome
 */
import type { Translator } from '../i18n/translator';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import type { IncompleteDeckCopyResult } from './incomplete-deck-copy';
import { holdDeckCommands, markDeckCommands, unmarkDeckCommands } from './progressive-commands';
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
	'insert.text.headerFooter',
	'insert.text.dateTime',
	'insert.text.slideNumber',
];
const INERT = '[data-pptx-inspector-card]';
const SELECTOR = [
	...WAITING_TABS.map((tab) => `[data-ribbon-group^="${tab}."]`),
	...WAITING_GROUPS.map((id) => `[data-ribbon-group="${id}"]`),
	...WAITING_CONTROLS.map((id) => `[data-ribbon-control="${id}"]`),
	INERT,
].join(',');

/** How soon buttons drawn into a held group are marked for assistive technology. */
const MARK_MS = 100;

const BUTTON_CSS =
	'margin:6px 0;padding:4px 10px;border-radius:4px;font:inherit;cursor:pointer;' +
	'color:inherit;background:transparent;border:1px solid currentColor';

/**
 * Attach to a viewer's root; it removes itself once the load has finished or failed, no command
 * waits any more and the user has closed the line that says which ones could not run. When the user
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
	const marks: Parameters<typeof markDeckCommands>[1] = new Map();
	let marking: ReturnType<typeof setTimeout> | undefined;
	let kept = false;
	/** A group draws its buttons, and their shadow trees, after it has come into the page. */
	const markSoon = () => {
		marking ??= setTimeout(() => {
			marking = undefined;
			markDeckCommands(held.keys(), marks, kept ? undefined : t('pptx.viewer.loadingSlidesQueued'));
		}, MARK_MS);
	};
	const hold = () => {
		for (const element of root.querySelectorAll<HTMLElement>(SELECTOR)) {
			if (held.has(element) || element.inert) continue;
			held.set(element, element.style.opacity);
			element.inert = element.matches(INERT);
			element.style.opacity = '0.45';
		}
		markSoon();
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
	const cancel = doc.createElement('button');
	cancel.type = 'button';
	cancel.style.cssText = BUTTON_CSS;
	cancel.hidden = true;
	cancel.addEventListener('click', () => {
		// The button goes: the keyboard returns to the editor, not to the page.
		root.querySelector<HTMLElement>('[data-pptx-editor-chrome]')?.focus({ preventScroll: true });
		const { asked } = controller.getSnapshot();
		controller.clearMissed();
		if (asked.length > 0) controller.cancelAsked();
	});
	line.append(count, notice, cancel);

	const incomplete = (): void => {
		line.dataset.pptxDeckIncomplete = '';
		line.style.pointerEvents = 'auto';
		line.style.borderColor = 'var(--office-danger,#c50f1f)';
		line.setAttribute('role', 'alert');
		count.removeAttribute('aria-hidden');
		const button = doc.createElement('button');
		button.type = 'button';
		button.textContent = t('pptx.viewer.deckIncompleteCopy');
		button.style.cssText = BUTTON_CSS;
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

	let seenRefused = 0;
	let detached = false;
	/** A control that has to wait for the deck was pressed. */
	let unavailable = false;
	let seenQueued = 0;
	const release = () => {
		stopHolding();
		clearTimeout(marking);
		unmarkDeckCommands(marks);
		for (const [element, opacity] of held) {
			element.inert = false;
			element.style.opacity = opacity;
		}
		held.clear();
	};
	const detach = () => {
		if (detached) return;
		detached = true;
		observer.disconnect();
		unsubscribe();
		line.remove();
		release();
	};
	const show = () => {
		const state = controller.getSnapshot();
		const { parsed, total, queued, refused, complete, failed, asked, missed } = state;
		const idle = asked.length === 0 && missed.length === 0;
		if ((complete && idle) || (failed && !state.kept)) {
			detach();
			return;
		}
		if (complete) {
			// Every command works again; what was asked for still waits for the user to stop typing.
			release();
			count.hidden = true;
		}
		if (state.kept) {
			if (!kept) {
				kept = true;
				// Nothing waits any more: every held button is unavailable now.
				unmarkDeckCommands(marks);
				markSoon();
				count.textContent = t('pptx.viewer.deckIncomplete', { loaded: parsed, total });
				notice.textContent = '';
				cancel.hidden = true;
				incomplete();
			} else if (refused > seenRefused) {
				notice.textContent = t('pptx.viewer.deckIncompleteRefused');
			}
			seenRefused = refused;
			return;
		}
		count.textContent = t('pptx.viewer.loadingSlides', { loaded: parsed, total });
		if (queued > seenQueued) unavailable = false;
		seenQueued = queued;
		cancel.hidden = idle;
		const action = t(asked.length > 0 ? 'pptx.common.cancel' : 'pptx.common.close');
		if (cancel.textContent !== action) cancel.textContent = action;
		line.style.pointerEvents = cancel.hidden ? 'none' : 'auto';
		const notRun =
			missed.length > 0
				? t('pptx.viewer.loadingSlidesMissed', { commands: missed.join(', ') })
				: '';
		const text =
			asked.length > 0
				? [notRun, t('pptx.viewer.loadingSlidesAsked', { commands: asked.join(', ') })]
						.filter(Boolean)
						.join(' ')
				: notRun
					? notRun
					: unavailable
						? t('pptx.viewer.loadingSlidesUnavailable')
						: queued > 0
							? t('pptx.viewer.loadingSlidesQueued')
							: refused > 0
								? t('pptx.viewer.loadingSlidesRefused')
								: '';
		if (notice.textContent !== text) notice.textContent = text;
	};
	const observer = new MutationObserver(() => {
		// The binding swapped its whole subtree (the loading screen for the editor).
		if (line.parentNode !== root) root.append(line);
		if (!controller.getSnapshot().complete) hold();
	});
	const stopHolding = holdDeckCommands(
		root,
		held,
		controller,
		() => {
			unavailable = true;
			if (kept) notice.textContent = t('pptx.viewer.deckIncompleteRefused');
			else show();
		},
		marks,
	);
	const unsubscribe = controller.subscribe(show);
	root.append(line);
	observer.observe(root, { childList: true, subtree: true });
	hold();
	show();
	return detach;
}
