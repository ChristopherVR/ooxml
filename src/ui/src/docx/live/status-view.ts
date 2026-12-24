// What the editor says about live changes: the AutoSave switch and the state in the title bar, the
// notice under the ribbon, and the word to a screen reader that others changed the document.
import type { LiveStatus } from '../../files/live-document';
import { liveText } from '../../files/live-text';
import { clearNoticeBar, showNoticeBar } from '../../notices/notice-bar';
import type { EditorCore } from '../editor-core';
import { translate } from '../localization';

/** The least time between two announcements. */
const ANNOUNCE_MS = 10_000;

export class LiveStatusView {
	readonly #notice: HTMLElement;
	readonly #announcer: HTMLElement;
	#shownNotice: string | undefined;
	#announced = -Infinity;

	constructor(
		private readonly core: EditorCore,
		private readonly provider: string | undefined,
	) {
		const doc = core.element.ownerDocument;
		this.#notice = doc.createElement('div');
		this.#notice.dataset.liveNotice = '';
		this.#announcer = doc.createElement('div');
		this.#announcer.className = 'dve-live-announcer';
		this.#announcer.setAttribute('role', 'status');
		core.shell.chrome!.signatures.notice.after(this.#notice, this.#announcer);
	}

	#text() {
		return liveText(this.core.locale, this.provider);
	}

	update(status: LiveStatus, isUnstored: boolean): void {
		const { titleBar } = this.core.shell.chrome!;
		const text = this.#text();
		const isOn = status.state !== 'off';
		const { state } = status;
		titleBar.setLive({
			autosave: {
				enabled: isOn,
				label: text.t('autosave'),
				stateLabel: text.t(isOn ? 'on' : 'off'),
				toggleLabel: text.t('autosave'),
				title: text.t('hint'),
			},
			// Off, the bar says of the file what it says of any other. Edits that cannot be saved by
			// themselves (a document switched to Viewing) are not "saved" either.
			...(isOn && {
				status: text.state(
					state === 'live' && isUnstored ? { ...status, state: 'pending' } : status,
				),
				isWorking: state === 'saving' || state === 'receiving',
			}),
		});
		const notice = text.notice(status);
		// One the user closed stays closed until there is something else to say.
		if (notice === this.#shownNotice) return;
		this.#shownNotice = notice;
		this.#notice.lang = text.lang;
		if (notice) showNoticeBar(this.#notice, notice, translate(this.core.locale, 'Close'));
		else clearNoticeBar(this.#notice);
	}

	/** Others changed the document on screen. */
	announce(): void {
		const now = Date.now();
		if (now - this.#announced < ANNOUNCE_MS) return;
		this.#announced = now;
		const text = this.#text();
		this.#announcer.lang = text.lang;
		// The same words again are only read when they are new in the region.
		const line = this.core.element.ownerDocument.createElement('span');
		line.textContent = text.t('updated');
		this.#announcer.replaceChildren(line);
	}

	remove(): void {
		this.core.shell.chrome?.titleBar.setLive(undefined);
		this.#notice.remove();
		this.#announcer.remove();
	}
}
