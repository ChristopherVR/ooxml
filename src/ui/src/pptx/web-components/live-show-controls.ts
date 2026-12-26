/**
 * The controls of Keep Slides Updated in a running show, for the slide show toolbar and for
 * Presenter View: a switch for the setting, a button for a version that waits and a word about it.
 * They follow the viewer they are in (`render/controller/live-show`) and stay hidden in one whose
 * presentation nobody else can change.
 */
import { watchLiveShow } from '../render';
import type { LiveShowSource } from '../render';
import { createLucideIcon } from './lucide-icon';

export interface LiveShowControls {
	readonly toggle: HTMLButtonElement;
	readonly update: HTMLButtonElement;
	/** Read out when a version waits. */
	readonly status: HTMLElement;
	connect(host: Element): void;
	disconnect(): void;
}

/** Where the keys of the show work again once the focused button is gone. */
function focusBehind(button: HTMLElement): void {
	let at: Node | null = button;
	while (at) {
		at = at.parentNode ?? (at instanceof ShadowRoot ? at.host : null);
		if (at instanceof HTMLElement && at.hasAttribute('tabindex')) {
			at.focus({ preventScroll: true });
			return;
		}
	}
}

export function createLiveShowControls(doc: Document): LiveShowControls {
	let source: LiveShowSource | undefined;
	let stop: (() => void) | undefined;
	const button = (control: string, run: () => void): HTMLButtonElement => {
		const node = doc.createElement('button');
		node.type = 'button';
		node.hidden = true;
		node.dataset.pptxLiveShow = control;
		node.addEventListener('click', run);
		// These keys press the button here; on the rest of a slide show they go to the next slide.
		node.addEventListener('keydown', (event) => {
			if (event.key === 'Enter' || event.key === ' ') event.stopPropagation();
		});
		return node;
	};
	const toggle = button('keep-updated', () => source?.setKeepUpdated(!source.view().isChecked));
	toggle.append(createLucideIcon(doc, 'refresh-cw'));
	const update = button('update-slides', () => source?.updateShow());
	update.className = 'update';
	const status = doc.createElement('span');
	status.className = 'live-status';
	status.setAttribute('role', 'status');
	return {
		toggle,
		update,
		status,
		connect(host) {
			stop?.();
			stop = watchLiveShow(host, (next) => {
				source = next;
				const view = next?.view();
				toggle.hidden = !view?.isEnabled;
				toggle.setAttribute('aria-pressed', String(view?.isChecked ?? false));
				toggle.setAttribute('aria-label', view?.label ?? '');
				toggle.title = view?.hint ?? '';
				const label = view?.notice?.update;
				const root = update.getRootNode() as Partial<DocumentOrShadowRoot>;
				if (label === undefined && !update.hidden && root.activeElement === update) {
					if (toggle.isConnected && !toggle.hidden) toggle.focus();
					else focusBehind(update);
				}
				update.hidden = label === undefined;
				update.textContent = label ?? '';
				update.title = view?.notice?.text ?? '';
				const text = view?.notice?.text ?? '';
				// The same words again would be read again.
				if (status.textContent !== text) status.textContent = text;
			});
		},
		disconnect() {
			stop?.();
			stop = undefined;
		},
	};
}
