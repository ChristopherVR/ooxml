import { $, badge, choose, escape, highlighted, task } from './ui.js';
import { icon } from './icons.js';
import { fileSize } from './library-model.js';
import { sameSavedFile, startWorker } from './content-search.js';

/** One active file per dialog. Paging away abandons both a late read and a slow parser. */
export function previewReader(makeWorker = startWorker) {
	let stop;
	function cancel() {
		stop?.();
		stop = undefined;
	}
	const validSize = (size) => Number.isSafeInteger(size) && size > 0 && size <= 32 * 1024 * 1024;
	async function read(load, show, passages, other) {
		cancel();
		let worker;
		const timer = setTimeout(() => finish(null), 20_000);
		const close = () => {
			clearTimeout(timer);
			worker?.terminate();
		};
		stop = close;
		function finish(preview) {
			if (stop !== close) return;
			cancel();
			show(preview);
		}
		try {
			const doc = await load();
			if (stop !== close) return;
			if (!validSize(doc?.bytes?.byteLength)) return finish(null);
			// Only reuse hits after checking that they still describe the saved revision.
			if (passages) return finish(passages);
			worker = makeWorker();
			worker.onmessage = (event) => finish(event.data?.preview ?? null);
			worker.onerror = worker.onmessageerror = (event) => {
				event.preventDefault();
				finish(null);
			};
			worker.postMessage({
				kind: doc.kind,
				bytes: doc.bytes,
				preview: true,
				...(other && { other }),
			});
		} catch {
			finish(null);
		}
	}
	function saved(store, file, show, passages, other) {
		return read(
			async () => {
				if (file.parent || !validSize(file.size) || (other && !validSize(other.byteLength))) return;
				const doc = await store.get(file.id);
				if (sameSavedFile(file, doc) && (!other || doc.name === file.name)) return doc;
			},
			show,
			passages,
			other,
		);
	}
	function compare(store, file, incoming, show) {
		return saved(store, file, show, undefined, incoming.bytes);
	}
	function converted(kind, getBytes, show) {
		return read(async () => ({ kind, bytes: await getBytes() }), show);
	}
	return { saved, converted, compare, cancel };
}

/** Both the library and chat follow only targets supplied by the local document readers. */
export function passageLine(item, term, select) {
	const line = document.createElement(item.target ? 'button' : 'div');
	const excerpt = highlighted(item.excerpt, term);
	line.innerHTML = `<small>${escape(item.location)}</small><span>${excerpt}</span>${item.target ? icon('forward') : ''}`;
	if (item.target) {
		line.type = 'button';
		line.title = 'Open at this location';
		line.onclick = () => select(item.target);
	}
	return line;
}

export function showPreview({ files, id, store, open, matches, term }) {
	const start = files.findIndex((file) => file.id === id);
	if (start < 0 || $('dialog').open) return;
	const reader = previewReader();
	const card = document.createElement('section');
	card.className = 'saved-preview';
	card.innerHTML = `<div class="preview-heading" aria-live="polite"></div>
		<div class="preview-body">
			<div class="preview-summary">
				<p class="preview-status" role="status"></p>
				<button type="button" class="text-link" hidden></button>
			</div>
			<div class="preview-lines"></div>
		</div>
		<div class="preview-actions">
			<div ${files.length < 2 ? 'hidden' : ''}>
				<button type="button" aria-label="Previous file" title="Previous file (Left arrow)">${icon('back')}</button>
				<span></span>
				<button type="button" aria-label="Next file" title="Next file (Right arrow)">${icon('forward')}</button>
			</div>
			<button class="primary" type="button">Open file</button>
		</div>`;
	const heading = card.querySelector('.preview-heading');
	const message = card.querySelector('.preview-status');
	const rows = card.querySelector('.preview-lines');
	const position = card.querySelector('.preview-actions span');
	const [previous, next, openFile] = card.querySelectorAll('.preview-actions button');
	const toggle = card.querySelector('.preview-summary button');
	let index = start;
	const dialog = choose('Saved file preview', card);
	const show = (file, target) => {
		dialog.close();
		task(() =>
			open(file.id, undefined, {
				focus: true,
				match: target && { target, revision: file.revision },
			}),
		);
	};
	function display(at, outline = false) {
		index = (at + files.length) % files.length;
		const file = files[index];
		const match = matches?.get(file.id);
		const hits = match && !outline;
		const passages = hits ? (match.passages ?? { items: [match] }) : undefined;
		card.classList.toggle('preview-matches', !!hits);
		toggle.hidden = !match;
		toggle.textContent = hits ? 'File overview' : 'Search matches';
		toggle.onclick = () => display(index, !outline);
		position.textContent = `${index + 1} of ${files.length}`;
		heading.innerHTML = `${badge(file.kind)}<div><h3>${escape(file.name)}</h3><small>${fileSize(file.size)} · Last saved ${escape(new Date(file.modified).toLocaleString())}</small></div>`;
		openFile.onclick = () => show(file);
		rows.replaceChildren();
		rows.parentElement.scrollTop = 0;
		message.textContent = 'Reading the saved copy on this device…';
		void reader.saved(
			store,
			file,
			(preview) => {
				if (!dialog.open || !card.isConnected) return;
				if (!preview) {
					message.textContent =
						'The saved text is unavailable. Open the file to view it in the editor.';
					return;
				}
				message.textContent = hits
					? preview.partial
						? 'Showing a selection of matches in the saved copy.'
						: 'Matching text in the saved copy.'
					: preview.items.length
						? preview.partial
							? 'Showing an excerpt of the saved text.'
							: 'Text from the saved copy.'
						: 'No text to preview. Open the file to see its layout.';
				for (const item of preview.items)
					rows.append(passageLine(item, hits ? term : '', (target) => show(file, target)));
			},
			passages,
		);
	}
	previous.onclick = () => display(index - 1);
	next.onclick = () => display(index + 1);
	const keyboard = (event) => {
		if (
			files.length < 2 ||
			event.ctrlKey ||
			event.metaKey ||
			event.altKey ||
			event.shiftKey ||
			!['ArrowLeft', 'ArrowRight'].includes(event.key)
		)
			return;
		event.preventDefault();
		const button = event.key === 'ArrowLeft' ? previous : next;
		button.focus();
		button.click();
	};
	dialog.addEventListener('keydown', keyboard);
	dialog.addEventListener(
		'close',
		() => {
			reader.cancel();
			card.remove();
			dialog.removeEventListener('keydown', keyboard);
		},
		{ once: true },
	);
	display(start);
}
