import { escape } from './ui.js';
import { suiteErrorMessage } from './errors.js';

function pageNumbers(numbers) {
	const labels = [];
	for (let i = 0; i < numbers.length; i++) {
		const first = numbers[i];
		while (numbers[i + 1] === numbers[i] + 1) i++;
		labels.push(first === numbers[i] ? first : first + '–' + numbers[i]);
	}
	return labels.join(', ');
}

/** Group repeated losses while retaining the original PDF locations. */
export function pageNotes(pages) {
	const groups = new Map();
	for (const page of pages) {
		for (const note of page.notes) {
			if (!groups.has(note)) groups.set(note, []);
			groups.get(note).push(page.number);
		}
	}
	return [...groups].map(([note, numbers]) => ({
		label: (numbers.length === 1 ? 'Page ' : 'Pages ') + pageNumbers(numbers),
		note,
	}));
}

export function reviewPages(pdf, content, { pending, update }) {
	const tools = document.createElement('div');
	tools.className = 'pdf-selection';
	const notes = document.createElement('details');
	notes.className = 'pdf-notes';
	const warnings = content.querySelector('.import-notices');
	warnings.before(tools);
	warnings.after(notes);
	function showNotes({ pages }) {
		notes.hidden = !pages.length;
		const label = pages.length === 1 ? '1 page' : pages.length + ' pages';
		notes.innerHTML = `<summary>Conversion notes for ${label}</summary><dl>${pageNotes(pages)
			.map(({ label, note }) => `<dt>${escape(label)}</dt><dd>${escape(note)}</dd>`)
			.join('')}</dl>`;
	}
	showNotes(pdf);
	if (pdf.count === 1) return;
	tools.innerHTML = `<form aria-label="PDF pages" novalidate>
		<label>First page<input type="number" min="1" required></label>
		<label>Last page<input type="number" min="1" required></label>
		<button disabled>Update copy</button>
	</form><p role="status"></p>`;
	const form = tools.querySelector('form');
	const [first, last, apply] = form.elements;
	first.max = last.max = String(pdf.count);
	first.valueAsNumber = pdf.from;
	last.valueAsNumber = pdf.to;
	const status = tools.querySelector('[role=status]');
	const controller = new AbortController();
	const { signal } = controller;
	let ready = pdf;
	function refresh() {
		const from = first.valueAsNumber;
		const to = last.valueAsNumber;
		const valid = first.validity.valid && last.validity.valid && from <= to;
		const changed = !valid || from !== ready.from || to !== ready.to;
		pending(changed);
		warnings.hidden = changed;
		notes.hidden = changed || !ready.pages.length;
		apply.disabled = !valid || !changed;
		const count = to - from + 1;
		status.textContent = !valid
			? `Enter page numbers from 1 to ${pdf.count}, in order.`
			: changed
				? 'Update the copy to review these pages.'
				: `Using ${count} of ${pdf.count} PDF pages.`;
	}
	form.oninput = refresh;
	form.onsubmit = async (event) => {
		event.preventDefault();
		if (apply.disabled || signal.aborted) return;
		first.readOnly = last.readOnly = apply.disabled = true;
		status.textContent = 'Converting selected pages…';
		try {
			const result = await pdf.select(first.valueAsNumber, last.valueAsNumber, signal);
			if (signal.aborted || !content.isConnected) return;
			ready = result.pdf;
			update(result);
			showNotes(ready);
			first.readOnly = last.readOnly = false;
			refresh();
			first.focus();
		} catch (error) {
			if (signal.aborted || !content.isConnected) return;
			first.readOnly = last.readOnly = apply.disabled = false;
			status.textContent = suiteErrorMessage(
				error,
				'Office could not convert these pages. Try a different range.',
			);
			first.focus();
		}
	};
	refresh();
	return () => controller.abort();
}
