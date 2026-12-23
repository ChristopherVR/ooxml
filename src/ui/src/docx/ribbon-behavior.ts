import { showCommandTips } from './ribbon-keytips';
import { fileButton, panelOf, tabButtons } from './ribbon-tab-api';

/**
 * Word's tab KeyTips (Alt, then a letter), by tab key. File is `F`. Draw's letter is ours: Word's own
 * is two letters, and a tab opens here on one.
 */
const KEY_TIPS: Record<string, string> = {
	home: 'H',
	insert: 'N',
	draw: 'D',
	design: 'G',
	layout: 'P',
	references: 'S',
	mailings: 'M',
	review: 'R',
	view: 'W',
	help: 'Y',
	'table-design': 'T',
	'table-layout': 'L',
	'header-footer': 'J',
};

const FREE_KEYS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ123456789';

/**
 * The KeyTip of each tab: Word's own, and for any other tab (one the user made or the host added)
 * the letter it asks for (`keytip`) or the first letter of its name that none of those uses, shown
 * now or not, so a table or header tab that appears never takes it over. A name without such a
 * letter gets the next free letter or digit. Past the last one a tab has none. The other
 * `contextual` tabs choose last, so the letters of the rest stay while they come and go.
 */
export function tabKeyTips(
	tabs: ReadonlyArray<{
		key: string;
		label: string;
		keytip?: string | undefined;
		contextual?: boolean;
	}>,
): Map<string, string> {
	const free = new Set(FREE_KEYS);
	for (const letter of ['F', ...Object.values(KEY_TIPS)]) free.delete(letter);
	const tips = new Map<string, string>();
	const order = [...tabs].sort((a, b) => Number(!!a.contextual) - Number(!!b.contextual));
	for (const { key, label, keytip } of order) {
		let tip = Object.hasOwn(KEY_TIPS, key) ? KEY_TIPS[key] : undefined;
		if (!tip) {
			// An accented letter counts as its base letter, which is on the keyboard.
			const letters = [keytip?.toUpperCase(), ...label.normalize('NFD').toUpperCase(), ...free];
			tip = letters.find((letter) => letter && free.has(letter));
			if (tip) free.delete(tip);
		}
		if (tip) tips.set(key, tip);
	}
	return tips;
}

/**
 * Runs `show` once `panel` has its commands: the Draw tab loads them when it is first selected. A
 * key, a press or leaving the ribbon before that means the user went on without the tips.
 */
function whenBuilt(root: HTMLElement, panel: HTMLElement, show: () => void): void {
	if (panel.childElementCount) return show();
	const events = ['keydown', 'pointerdown', 'focusout'];
	const stop = () => {
		built.disconnect();
		for (const event of events) root.removeEventListener(event, stop, true);
	};
	const built = new MutationObserver(() => {
		stop();
		show();
	});
	built.observe(panel, { childList: true });
	for (const event of events) root.addEventListener(event, stop, true);
}

/** The badge style. The tabs live in the shared ribbon's shadow root, which editor CSS cannot reach. */
const BADGE_STYLE =
	'position:absolute;bottom:-2px;left:50%;z-index:70;transform:translateX(-50%);min-width:16px;' +
	'padding:1px 4px;border:1px solid var(--office-border,#ccc);border-radius:3px;background:#1f1f1f;' +
	"color:#fff;font:600 11px/14px 'Segoe UI',Arial,sans-serif;text-align:center;pointer-events:none";

/**
 * Ribbon KeyTips. The shared ribbon owns collapse and peek (`collapsible`); here, when the ribbon
 * is focused with Alt or F10 (the host fires `dve-keytips`), tab badges appear and the matching
 * letter opens that tab (`F` opens File); the tab's commands then show their own tips (see
 * ribbon-keytips.ts).
 */
export function attachRibbonBehavior(root: HTMLElement): void {
	root.toggleAttribute('collapsible', true);
	let hideTips: (() => void) | undefined;
	root.addEventListener('dve-keytips', () => {
		hideTips?.();
		const tabs = tabButtons(root);
		const tips = tabKeyTips(
			tabs.map((tab) => ({
				key: tab.dataset.tab ?? '',
				label: tab.textContent ?? '',
				keytip: tab.dataset.keytip,
				contextual: 'contextual' in (panelOf(root, tab.dataset.tab ?? '')?.dataset ?? {}),
			})),
		);
		const targets: Array<{ tab: HTMLElement; key: string | undefined; panel: string | undefined }> =
			[
				...(fileButton(root) ? [{ tab: fileButton(root)!, key: 'F', panel: undefined }] : []),
				...tabs.map((tab) => ({
					tab,
					key: tips.get(tab.dataset.tab ?? ''),
					panel: tab.dataset.tab,
				})),
			];
		const badges = targets.flatMap(({ tab, key, panel }) => {
			if (!key) return [];
			const badge = document.createElement('span');
			badge.className = 'dve-keytip';
			badge.style.cssText = BADGE_STYLE;
			badge.textContent = key;
			badge.setAttribute('aria-hidden', 'true');
			tab.append(badge);
			return [{ badge, key, tab, panel }];
		});
		const stop = () => {
			for (const { badge } of badges) badge.remove();
			root.removeEventListener('keydown', onKey, true);
			root.removeEventListener('pointerdown', stop, true);
			root.removeEventListener('focusout', onFocusOut);
			hideTips = undefined;
		};
		const onKey = (event: KeyboardEvent) => {
			if (event.key === 'Alt' || event.key === 'Shift') return;
			const match = badges.find(({ key }) => key === event.key.toUpperCase());
			stop();
			if (!match || event.ctrlKey || event.metaKey) return;
			event.preventDefault();
			event.stopPropagation();
			match.tab.click();
			match.tab.focus();
			// Word's second level: the tab's commands get their own tips.
			const panel = match.panel ? panelOf(root, match.panel) : null;
			if (panel)
				whenBuilt(root, panel, () => showCommandTips(root, panel, () => match.tab.focus()));
		};
		const onFocusOut = (event: FocusEvent) => {
			if (!event.relatedTarget || !root.contains(event.relatedTarget as Node)) stop();
		};
		root.addEventListener('keydown', onKey, true);
		root.addEventListener('pointerdown', stop, true);
		root.addEventListener('focusout', onFocusOut);
		hideTips = stop;
	});
}
