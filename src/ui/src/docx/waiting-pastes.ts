// Pastes that wait: for the code that reads a copy, or for what another window sent with it. What is
// typed meanwhile stays, behind the paste.
import { Slice } from 'prosemirror-model';
import { TextSelection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { COPY_ATTRIBUTE, keepReceived } from './copied-parts';
import { loadPasteTools } from './paste-tools';
import { pasteOptionsFor } from './paste-options';

interface Place {
	from: number;
	to: number;
}

export function waitingPastes(host: {
	source(): object;
	/** The code did not load, so a paste is only of text. */
	incomplete(): void;
}) {
	/** Where they go, as the text changes. */
	const places = new Set<Place>();
	let last: Promise<void> = Promise.resolve();
	const select = (view: EditorView, { from, to }: Place, tr = view.state.tr) => {
		const place = TextSelection.between(tr.doc.resolve(from), tr.doc.resolve(to));
		if (tr.docChanged || !tr.selection.eq(place)) view.dispatch(tr.setSelection(place));
	};
	const put = (view: EditorView, html: string, text: string, event: ClipboardEvent, at: Place) => {
		const { doc, selection, tr } = view.state;
		const { from: caret, to } = selection;
		const later = caret > at.to;
		// In the same paragraph it goes in again, as if the paste had been made at once.
		const typed =
			later && selection.$from.sameParent(doc.resolve(at.to))
				? doc.slice(at.to, caret)
				: Slice.empty;
		const behind = [...places].map((place) => ({ place, ...place }));
		const now = { from: caret, to };
		if (later && !typed.size) places.add(now);
		if (typed.size) tr.delete(at.to, caret);
		select(view, at, tr);
		// Its own, not those of a paste that was made since.
		pasteOptionsFor(view, { html, text });
		try {
			view.pasteHTML(html, event);
		} catch {
			// Something in the copy cannot be used here: its text can.
			view.pasteHTML(html.replaceAll(COPY_ATTRIBUTE, 'data-was-copy'), event);
		} finally {
			if (typed.size) {
				view.dispatch(view.state.tr.replaceSelection(typed));
				// A paste that waits in what was typed has the same distance to its end.
				const moved = view.state.selection.from - caret;
				for (const { place, from, to } of behind)
					if (from >= at.to && to <= caret)
						Object.assign(place, { from: from + moved, to: to + moved });
			} else {
				// A paste that was made at the same place goes behind this one, not in front of it.
				const end = view.state.selection.from;
				for (const { place, from, to } of behind)
					if (from === at.from && to === at.to) Object.assign(place, { from: end, to: end });
				if (places.delete(now)) select(view, now);
			}
		}
	};
	return {
		follow(tr: Transaction): void {
			if (!tr.docChanged) return;
			for (const at of places) {
				at.from = tr.mapping.map(at.from, -1);
				// What is typed over the selection takes its place: the paste must not replace that.
				const { pos, deletedBefore } = tr.mapping.mapResult(at.to, -1);
				at.to = deletedBefore ? at.from : pos;
			}
		},
		/** Pastes `html` when all is ready; `sent` is what its window sent with it. */
		paste(view: EditorView, html: string, event: ClipboardEvent, sent: string | undefined): void {
			const { from, to } = view.state.selection;
			const at = { from, to };
			const source = host.source();
			const text = event.clipboardData?.getData('text/plain') ?? '';
			places.add(at);
			const run = async () => {
				const tools = await loadPasteTools();
				if (!tools) host.incomplete();
				const parts = sent && (await tools?.readCopy(sent));
				if (parts) keepReceived(html, parts);
				places.delete(at);
				if (!view.isDestroyed && view.editable && host.source() === source)
					put(view, html, text, event, at);
			};
			// In their order, whatever takes longer; one that fails is reported and stops no other.
			last = last.then(run, run);
		},
	};
}
