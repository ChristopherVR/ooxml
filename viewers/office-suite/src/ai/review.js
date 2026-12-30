/**
 * Reviewing proposed edits inside the document itself. Word shows them natively, as tracked
 * changes by "Assistant" that its Review tab accepts or rejects one by one. Excel, PowerPoint and
 * Visio have no tracked changes, so the editor shows the file as it would be, read only, and a
 * panel walks through each change: it selects the change in the editor, and each one can be kept
 * or undone before the kept ones are applied as one saved, undoable version.
 */
import { badge, task } from '../ui.js';
import { editWord, prepareChanges, reviewSpreadsheet } from '../ai-operations.js';
import { changeBody, changePlace } from './change-view.js';
import { effectsView } from './text-diff.js';
import { choiceNote, choose, ORDER_NOTE, orderMatters, prerequisites } from './edit-order.js';

const el = (tag, className, text) =>
	Object.assign(document.createElement(tag), {
		...(className ? { className } : {}),
		...(text !== undefined ? { textContent: text } : {}),
	});

/**
 * Opens `ref` (a file the request read) with `items` ({ change, detail, index }) shown in place.
 * `applied(indexes)` reports the card indexes that were saved into the file.
 */
export async function reviewInDocument({ ref, items, store, sessions, open, refresh, applied }) {
	await open(ref.id);
	const session = await sessions.sessions.get(ref.id)?.ready;
	if (!session) throw new Error(`${ref.name} could not be opened.`);
	// A review already on screen is replaced; anything else unsaved must be saved first.
	if (!session.preview && sessions.isDirty(ref.id))
		throw new Error(`Save ${ref.name} before reviewing suggestions.`);
	const original = await store.get(ref.id);
	if (original.revision !== ref.revision)
		throw new Error(`${ref.name} changed. Ask again using the latest version.`);
	session.node.querySelector('.review-panel')?.remove();
	const word = ref.kind === 'docx';
	const changes = items.map(({ change }) => change);
	let kept = items.map(() => true);
	// Leaving out an edit leaves out the ones that only make sense after it.
	const needs = prerequisites(
		changes,
		items.map(({ detail }) => detail?.adds),
	);
	/** What the core says of each kept spreadsheet edit, and where it is in the previewed file. */
	let steps = [];
	const views = [];
	// A spreadsheet shows what else the kept changes recalculate, and applies that reviewed proposal.
	const effects = el('div');
	const proposals = {};

	/** The editor shows the document with the kept changes (Word: all of them, as redlines). */
	async function preview() {
		let bytes;
		if (word) {
			bytes = await editWord(changes, original, { asSuggestions: true });
		} else {
			const chosen = changes.filter((_, i) => kept[i]);
			if (ref.kind === 'xlsx') {
				const review = await reviewSpreadsheet(chosen, original);
				delete proposals[ref.id];
				if (review.proposal) proposals[ref.id] = review.proposal;
				const next = review.steps.values();
				steps = kept.map((keep) => (keep ? next.next().value : undefined));
				effects.replaceChildren(effectsView(review));
			}
			bytes = chosen.length
				? (await prepareChanges(chosen, [original], proposals))[0].bytes
				: original.bytes;
		}
		views.forEach((_, i) => render(i));
		await sessions.reload({ ...original, bytes });
		session.editor.readOnly?.(!word);
		// The preview is not saved: the session counts as changed until it is applied or discarded.
		if (word) {
			session.version++;
			sessions.update();
		}
	}

	/** Shows change `i` as it stands; one that is left out keeps what was last known of it. */
	function render(i) {
		const { change, detail } = items[i];
		const { li, where, body, toggle } = views[i];
		li.classList.toggle('skipped', !kept[i]);
		if (toggle) toggle.textContent = kept[i] ? 'Undo' : 'Keep';
		// A spreadsheet edit is found where the other kept edits leave it, if anything is left.
		where.disabled = word || (ref.kind === 'xlsx' && !steps[i]?.at);
		if (ref.kind === 'xlsx' && !steps[i] && body.hasChildNodes()) return;
		where.textContent = changePlace(detail, steps[i], i);
		body.replaceChildren(changeBody(change, detail, steps[i], { compact: true }));
	}
	function reveal(i) {
		const at = steps[i]?.at;
		if (ref.kind !== 'xlsx') session.editor.reveal?.(changes[i]);
		else if (at)
			session.editor.reveal?.({
				type: 'cells',
				sheetIndex: at.sheet,
				cells: at.ranges.map((address) => ({ address })),
			});
	}

	const panel = el('aside', 'review-panel');
	panel.setAttribute('aria-label', 'Assistant suggestions');
	const head = el('div', 'review-head');
	head.innerHTML = `${badge(ref.kind)}<strong>${items.length} suggestion${items.length === 1 ? '' : 's'}</strong>`;
	const collapse = el('button', 'review-collapse', '−');
	collapse.type = 'button';
	collapse.setAttribute('aria-label', 'Collapse suggestions');
	collapse.onclick = () => {
		const folded = panel.classList.toggle('folded');
		collapse.textContent = folded ? '+' : '−';
		collapse.setAttribute('aria-label', folded ? 'Expand suggestions' : 'Collapse suggestions');
	};
	head.append(collapse);
	const help = el(
		'p',
		'review-help',
		word
			? 'Shown in the document as tracked changes by Assistant. Accept or reject each one from the Review tab and choose Close to keep the result, or decide for all of them here.'
			: 'The document shows these changes in place. Select one to find it; undo any you do not want, then apply the rest.',
	);
	const held = el(
		'p',
		'review-help',
		`Until you ${word ? 'decide' : 'apply or discard them'}, nothing is saved, and Save As, Export, Download, Print, Share and Copy are off for this document.`,
	);
	const list = el('ol', 'review-list');
	const linked = el('p', 'review-help');
	linked.setAttribute('role', 'status');
	items.forEach((_, i) => {
		const li = list.appendChild(el('li', 'review-item'));
		const where = el('button', 'review-where');
		where.type = 'button';
		where.title = word ? 'Find it in the document' : 'Select it in the editor';
		where.onclick = () => task(() => reveal(i));
		const body = el('div', 'review-change');
		li.append(where, body);
		views[i] = { li, where, body };
		if (!word) {
			const toggle = el('button', 'review-toggle', 'Undo');
			toggle.type = 'button';
			toggle.onclick = () => task(() => (turn = turn.catch(() => {}).then(() => toggleChange(i))));
			li.append(toggle);
			views[i].toggle = toggle;
		}
		render(i);
	});
	/** One change at a time, so the editor never shows an older choice than the panel. */
	let turn = Promise.resolve();
	async function toggleChange(i) {
		const before = kept;
		const { chosen, also } = choose(needs, kept, i, !kept[i]);
		kept = chosen;
		// Nothing is applied until the editor shows what would be saved.
		apply.disabled = true;
		try {
			await preview();
			linked.textContent = choiceNote(
				also.map((other) => items[other].index),
				kept[i],
			);
		} catch (error) {
			kept = before;
			await preview();
			throw error;
		} finally {
			apply.disabled = !kept.some(Boolean);
		}
	}
	const actions = el('div', 'review-actions');
	const apply = el('button', 'primary', word ? 'Accept all' : 'Apply kept changes');
	const discard = el('button', '', word ? 'Reject all' : 'Discard');
	apply.type = discard.type = 'button';
	actions.append(apply, discard);
	if (word) {
		const leave = el('button', '', 'Close');
		leave.type = 'button';
		leave.title = 'Keep the tracked changes in the document to review in Word';
		leave.onclick = () => finish();
		actions.append(leave);
	}
	if (orderMatters(changes, ref.id)) help.append(` ${ORDER_NOTE}`);
	panel.append(head, help, held, list, linked, effects, actions);

	function finish() {
		sessions.setPreview(session, false);
		session.editor.readOnly?.(false);
		panel.remove();
	}
	apply.onclick = () =>
		task(async () => {
			apply.disabled = discard.disabled = true;
			try {
				const latest = await store.get(ref.id);
				if (latest.revision !== original.revision)
					throw new Error(`${ref.name} changed. Ask again using the latest version.`);
				const chosen = items.filter((_, i) => kept[i]);
				const [next] = await prepareChanges(
					chosen.map(({ change }) => change),
					[original],
					proposals,
				);
				await store.commit([{ document: next, expected: original.revision }], 'Assistant edits');
				await sessions.reload(next);
				sessions.update();
				await refresh();
				applied(
					chosen.map(({ index }) => index),
					next,
				);
				finish();
			} finally {
				apply.disabled = discard.disabled = false;
			}
		});
	discard.onclick = () =>
		task(async () => {
			await sessions.reload(await store.get(ref.id));
			sessions.update();
			finish();
		});

	// Until the panel applies, discards or (Word) keeps the suggestions, the session is a preview:
	// nothing takes it out of the suite, and a request reads the file as last saved.
	sessions.setPreview(session, true);
	try {
		await preview();
	} catch (error) {
		await sessions.reload(original);
		finish();
		throw error;
	}
	session.node.append(panel);
	if (!word) reveal(0);
	return panel;
}
