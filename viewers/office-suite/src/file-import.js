import { targetOf } from './local-files.js';
import { suiteFileKind } from 'ooxml-ui/suite';
import { $, badge, choose, escape, notify } from './ui.js';
import { reportSuiteError } from './errors.js';
import { reviewPages } from './pdf-review.js';
import { canConvertImport } from './convert-import-types.js';
import { readLocalBytes } from './read-local-bytes.js';

/** Every conversion asks before writing. Cancelling one file leaves the rest of the batch intact. */
async function confirmImport(name, target, warnings, app, getBytes, pdf) {
	const kind = suiteFileKind(target);
	const content = document.createElement('div');
	content.className = 'import-confirm';
	content.innerHTML = `<div class="import-review" role="region" aria-label="Conversion details" tabindex="0">
		<div class="import-name">${badge(kind)}<div><strong>${escape(target)}</strong><small>From ${escape(name)}</small></div></div>
		<p>Office will save a separate copy in this workspace. Keep the original for details the conversion may lose.</p>
		<ul class="import-notices"></ul>
		<button type="button" class="text-link" aria-controls="import-excerpt" aria-expanded="false">Preview converted text</button>
		<div id="import-excerpt" hidden><p class="preview-status" role="status"></p><div class="preview-lines"></div></div>
	</div>
	<div class="import-actions"><button type="button" autofocus>Cancel</button>
		<button type="button" class="primary">Import converted copy</button></div>`;
	const [preview, cancel, accept] = content.querySelectorAll('button');
	const excerpt = content.querySelector('#import-excerpt');
	const message = excerpt.querySelector('.preview-status');
	const rows = excerpt.querySelector('.preview-lines');
	// A drop or a slow conversion can finish while another form owns the shared dialog.
	const dialog = $('dialog');
	while (dialog.open)
		await new Promise((resolve) => dialog.addEventListener('close', resolve, { once: true }));
	choose(`Convert ${app} file`, content);
	let reader;
	const list = content.querySelector('.import-notices');
	function update(copy) {
		content.querySelector('.import-name strong').textContent = copy.name;
		list.innerHTML = copy.warnings.map((warning) => '<li>' + escape(warning) + '</li>').join('');
		list.hidden = !copy.warnings.length;
	}
	update({ name: target, warnings });
	let reading = 0;
	function pending(changed) {
		accept.disabled = preview.disabled = changed;
		if (!changed) return;
		reading++;
		reader?.cancel();
		excerpt.hidden = true;
		rows.replaceChildren();
		message.textContent = '';
		preview.setAttribute('aria-expanded', 'false');
		preview.textContent = 'Preview converted text';
	}
	const endReview = pdf && reviewPages(pdf, content, { pending, update });
	preview.onclick = async () => {
		const request = ++reading;
		const expand = excerpt.hidden;
		preview.setAttribute('aria-expanded', String(expand));
		preview.textContent = expand ? 'Hide converted text' : 'Preview converted text';
		excerpt.hidden = !expand;
		rows.replaceChildren();
		if (!expand) return reader?.cancel();
		message.textContent = 'Reading the converted copy on this device…';
		const unavailable = 'Preview unavailable. You can still import or cancel.';
		const module = await import('./saved-preview.js').catch(() => null);
		if (request !== reading || excerpt.hidden || !dialog.open || !content.isConnected) return;
		if (!module) {
			message.textContent = unavailable;
			return;
		}
		reader ??= module.previewReader();
		void reader.converted(kind, getBytes, (result) => {
			if (request !== reading || !dialog.open || !content.isConnected) return;
			message.textContent = !result
				? unavailable
				: result.items.length
					? 'Text from the converted copy. Layout and images are omitted.'
					: 'No text to preview. The copy may contain pictures or drawings.';
			for (const { location, excerpt } of result?.items ?? [])
				rows.append(module.passageLine({ location, excerpt }, ''));
			preview.scrollIntoView({ block: 'start' });
		});
	};
	return new Promise((resolve) => {
		let approved = false;
		cancel.onclick = () => dialog.close();
		accept.onclick = () => {
			approved = true;
			dialog.close();
		};
		const closed = () => {
			// close() queues its event. An earlier dialog may have closed just before we opened.
			if (dialog.open && content.isConnected) return;
			dialog.removeEventListener('close', closed);
			endReview?.();
			reader?.cancel();
			content.remove();
			resolve(approved);
		};
		dialog.addEventListener('close', closed);
	});
}
export async function importFiles(items, { store, open, refresh, created, disk }) {
	for (const file of items) {
		try {
			const excelBinary = /\.xl(?:sb?|a)$/i.test(file.name);
			const convert = canConvertImport(file.name);
			// Reject unsupported types before a workspace write can mask the reason.
			if (!excelBinary && !convert) suiteFileKind(file.name);
			if (file.size > 32 * 1024 * 1024) throw new Error('Choose a file smaller than 32 MB.');
			let bytes;
			try {
				bytes = await readLocalBytes(file);
			} catch {
				reportSuiteError(
					undefined,
					'Could not read a selected file. Choose it again or try a local copy.',
				);
				continue;
			}
			let item = { name: file.name, bytes };
			if (convert) {
				const { convertImport } = await import('./convert-import.js');
				item = await convertImport(item.name, item.bytes, confirmImport);
				if (!item) continue;
			} else if (excelBinary) {
				const { convertXlsb } = await import('./xlsb-import.js');
				item = await convertXlsb(item.name, item.bytes, confirmImport);
				if (!item) continue;
			}
			let doc;
			try {
				// A converted copy is another file than the one on disk, so it is never linked to it.
				const target = item.bytes === bytes ? await targetOf(file) : undefined;
				doc = target
					? await disk.open(
							{ ...item, stamp: { size: file.size, modified: file.lastModified } },
							target,
						)
					: await store.create(item.name, item.bytes);
			} catch (error) {
				// The library has the document, but Office could not remember its file on disk.
				doc = error?.doc;
				if (doc)
					reportSuiteError(
						undefined,
						`${doc.name} is open from the library, but Save cannot write to the file on disk. Open the file again to retry.`,
					);
			}
			if (!doc) {
				// The file was already selected; an aborted workspace write is not a picker cancellation.
				reportSuiteError(
					undefined,
					'Could not save a selected file to this workspace. Open that file again to retry.',
				);
				continue;
			}
			created?.(doc.id);
			await open(doc.id, undefined, { focus: true });
			if (item.warnings?.length) notify(item.warnings.join(' '));
		} catch (error) {
			reportSuiteError(error, 'A selected file could not be opened. Try opening it again.');
		}
	}
	if (items.length)
		await refresh().catch(() =>
			reportSuiteError(
				undefined,
				'The Home list did not refresh after importing. Save any open edits before reloading Office.',
			),
		);
}
