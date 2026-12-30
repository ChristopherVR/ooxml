/**
 * What is selected in the open file, for the assistant pane: a chip over the message that says
 * what the question is about. Only the place is kept here; the text is read with the file.
 */
import { badge, escape } from '../ui.js';
import { selectionLabel } from './selection-label.js';

/** Where a file opens: the first cell or slide. Nobody chose it, so a question is not about it. */
const untouched = ({ sheetIndex, range, slideIndex, elementIds }) =>
	(sheetIndex === 0 && range === 'A1') || (slideIndex === 0 && !elementIds);

/**
 * Follows the selection of the open editor while the pane is shown. Every editor changes it with
 * the pointer or the keyboard, so those are watched instead of four different events. Presses in
 * the pane itself are not: clicking the message box must not lose what the question is about.
 */
export function followSelection({ host, pane, read, attached }) {
	let current = null,
		dismissed = '',
		timer;
	const key = (s) => (s ? JSON.stringify(s) : '');
	function draw() {
		const shown = current && attached(current.id);
		host.hidden = !shown;
		if (!shown) return host.replaceChildren();
		const label = selectionLabel(current);
		host.innerHTML = `<span class="chat-chip chat-selection" title="The question is about this part of the file">${badge(current.kind)}<span>${escape(label)}</span><button type="button" aria-label="Ask about the whole file, not ${escape(label)}">×</button></span>`;
		host.querySelector('button').onclick = () => {
			dismissed = key(current);
			current = null;
			draw();
		};
	}
	/** `chosen` when the user just worked in the document, so even its first cell is a choice. */
	function sync({ chosen = false } = {}) {
		if (pane.hidden) return;
		let next = read();
		if (!chosen && next && untouched(next) && key(next) !== key(current)) next = null;
		if (key(next) === dismissed) return;
		if (next) dismissed = '';
		if (key(next) === key(current)) return;
		current = next;
		draw();
	}
	const changed = (event) => {
		if (pane.hidden || pane.contains(event.target)) return;
		clearTimeout(timer);
		const chosen = Boolean(event.target.closest?.('.document-host'));
		timer = setTimeout(() => sync({ chosen }), 120);
	};
	for (const type of ['pointerup', 'keyup']) document.addEventListener(type, changed, true);
	return {
		/** Read again for the request itself: it may be sent before the chip has caught up. */
		get current() {
			sync();
			return current && attached(current.id) ? current : null;
		},
		sync,
		draw,
		clear() {
			current = null;
			draw();
		},
	};
}
