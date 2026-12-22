/** The dialog for edits that OneDrive's newer version overlaps, loaded when a save meets one. */
import { conflictArchive, conflictDetailsHtml } from './onedrive-conflict.js';
import { choose, download, escape, task } from './ui.js';

/** What the user chose: 'copy', 'latest' or 'cancel'. `html` puts the provider's name in a text. */
export function resolveConflict({ doc, conflict }, { html, canCopy }) {
	return new Promise((resolve) => {
		const content = document.createElement('div');
		content.id = 'onedrive-conflict';
		content.innerHTML = `<p>Some edits in <strong>${escape(doc.name)}</strong> could not be combined automatically. Independent changes are merged during Save; the remaining changes overlap or cannot be matched safely. Your edits are saved on this device.</p>
				<p>The OneDrive version is ${escape(conflict.remote.file.name)}. Saving a copy keeps the original unchanged. Opening the latest first keeps your edits as a separate file in your library.</p>
				<details id="onedrive-conflict-details"><summary>Details</summary><div class="cloud-conflict-details">Loading...</div></details>
				<div class="cloud-recovery-actions"><button data-cloud-recovery="copy" class="primary">Save my edits as a OneDrive copy</button><button data-cloud-recovery="latest">Keep local copy and open latest</button><button data-cloud-recovery="download">Download my edits</button><button data-cloud-recovery="download-latest">Download latest OneDrive version</button><button data-cloud-recovery="archive">Download all versions (.zip)</button><button data-cloud-recovery="cancel">Keep editing</button></div>`;
		content.innerHTML = html(content.innerHTML);
		showConflictDetails(content.querySelector('#onedrive-conflict-details'), conflict);
		content.querySelector('[data-cloud-recovery="copy"]').disabled = !canCopy;
		if (conflict.remote.file.kind !== doc.kind) {
			content.querySelector('[data-cloud-recovery="latest"]').disabled = true;
			const note = document.createElement('p');
			note.textContent =
				'The cloud file changed format. Save your edits as a separate cloud copy before reopening that link.';
			content.append(note);
		}
		const dialog = choose('Resolve overlapping edits', content);
		let done = false;
		const finish = (action) => {
			if (done) return;
			done = true;
			dialog.removeEventListener('close', closed);
			dialog.close();
			resolve(action);
		};
		const closed = () => finish('cancel');
		dialog.addEventListener('close', closed);
		content.addEventListener('click', (event) => {
			const action = event.target.closest('[data-cloud-recovery]')?.dataset.cloudRecovery;
			if (action === 'archive') {
				const button = content.querySelector('[data-cloud-recovery="archive"]');
				button.disabled = true;
				void task(async () => {
					try {
						const archive = await conflictArchive(doc, conflict);
						if (!done) download(archive);
					} catch (cause) {
						throw new Error(
							'Could not create the recovery archive. Download each version separately.',
							{ cause },
						);
					} finally {
						button.disabled = false;
					}
				});
			} else if (action === 'download') download(doc);
			else if (action === 'download-latest')
				download({
					name: conflict.remote.file.name.replace(/(\.[^.]+)$/u, ' (OneDrive version)$1'),
					bytes: conflict.remote.bytes,
				});
			else if (action) finish(action);
		});
	});
}

/**
 * The conflict dialog's Details: why combining stopped and which parts of the package changed in
 * OneDrive and on this device since the file was opened. Computed when first expanded.
 */
function showConflictDetails(details, conflict) {
	if (!details) return;
	const body = details.querySelector('.cloud-conflict-details');
	details.addEventListener(
		'toggle',
		() => {
			void (async () => {
				try {
					const { diffOpcPackages } = await import('ooxml-core/opc');
					const [remote, local] = await Promise.all([
						diffOpcPackages(conflict.base.bytes, conflict.remote.bytes),
						diffOpcPackages(conflict.base.bytes, conflict.local),
					]);
					body.innerHTML = conflictDetailsHtml(conflict.issues, { remote, local }, escape);
				} catch (error) {
					body.innerHTML = conflictDetailsHtml(conflict.issues, { error }, escape);
				}
			})();
		},
		{ once: true },
	);
}
