import { suiteFileKind } from 'ooxml-ui/suite';
import { choose, notify } from './ui.js';
import { reportSuiteError } from './errors.js';
import { canConvertImport } from './convert-import-types.js';

/** Every conversion asks before writing. Cancelling one file leaves the rest of the batch intact. */
function confirmImport(name, target, warnings, app = 'Excel') {
	const content = document.createElement('div');
	content.className = 'import-confirm';
	const summary = document.createElement('p');
	summary.textContent = `Import ${name} as ${target}? Only the converted copy will be stored in this workspace. Keep the original file for features that may be lost.`;
	content.append(summary);
	for (const warning of warnings) {
		const paragraph = document.createElement('p');
		paragraph.textContent = warning;
		content.append(paragraph);
	}
	const cancel = document.createElement('button');
	cancel.textContent = 'Cancel';
	const accept = document.createElement('button');
	accept.textContent = 'Import converted copy';
	accept.className = 'primary';
	cancel.autofocus = true;
	const actions = document.createElement('div');
	actions.className = 'import-actions';
	actions.append(cancel, accept);
	content.append(actions);
	const dialog = choose(`Convert ${app} file`, content);
	return new Promise((resolve) => {
		let approved = false;
		cancel.onclick = () => dialog.close();
		accept.onclick = () => {
			approved = true;
			dialog.close();
		};
		dialog.addEventListener('close', () => resolve(approved), { once: true });
	});
}
export async function importFiles(items, { store, open, refresh, created }) {
	for (const file of items) {
		try {
			const excelBinary = /\.xl(?:sb?|a)$/i.test(file.name);
			const convert = canConvertImport(file.name);
			// Reject unsupported types before a workspace write can mask the reason.
			if (!excelBinary && !convert) suiteFileKind(file.name);
			if (file.size > 32 * 1024 * 1024) throw new Error('Choose a file smaller than 32 MB.');
			let bytes;
			try {
				bytes = await file.arrayBuffer();
			} catch {
				reportSuiteError(
					undefined,
					'Could not read a selected file. Choose it again or try a local copy.',
				);
				continue;
			}
			let item = { name: file.name, bytes: new Uint8Array(bytes) };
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
				doc = await store.create(item.name, item.bytes);
			} catch {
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
