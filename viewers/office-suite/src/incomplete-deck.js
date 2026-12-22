import { choose, escape } from './ui.js';

/**
 * Asks before tabs close whose presentations stayed open after their load failed: their edits
 * cannot be saved over the full file. Resolves to true when they may be thrown away.
 */
export function confirmCloseIncomplete(names) {
	return new Promise((resolve) => {
		const content = document.createElement('div');
		content.innerHTML = `<p><strong>${names.map(escape).join(', ')}</strong> did not finish loading, so your edits cannot be saved over the full file. To keep them, go back and use "Save the loaded slides as a copy" in the presentation.</p><p>The file in this workspace is unchanged.</p><button type="button" data-discard>Close without saving</button> <button type="button" class="primary" data-stay>Go back</button>`;
		const dialog = choose('Close without saving?', content);
		let discard = false;
		content.querySelector('[data-discard]').onclick = () => {
			discard = true;
			dialog.close();
		};
		content.querySelector('[data-stay]').onclick = () => dialog.close();
		dialog.addEventListener('close', () => resolve(discard), { once: true });
	});
}
