import { reportSuiteError } from './errors.js';
import { $, choose, escape, task } from './ui.js';

/** Keep feedback in the top-layer dialog where a keyboard or screen reader user can reach it. */
function cloudFormFeedback(form) {
	const alert = document.createElement('div');
	alert.setAttribute('role', 'alert');
	const status = document.createElement('div');
	status.setAttribute('role', 'status');
	form.append(alert, status);
	const isCurrent = () => $('dialog').open && form.isConnected;
	return {
		isCurrent,
		clear() {
			alert.textContent = '';
			status.textContent = '';
		},
		failed(error, fallback) {
			if (error?.name === 'AbortError') return;
			if (isCurrent()) alert.textContent = fallback;
			else reportSuiteError(undefined, fallback);
		},
		done(text) {
			if (isCurrent()) status.textContent = text;
		},
	};
}

export function showCloudShare({ cloud, options, store, html, message, doc, unsaved }) {
	const content = document.createElement('form');
	content.id = 'onedrive-share-form';
	content.innerHTML = `<p>Share the connected OneDrive file. The existing link keeps current permissions. Creating a new view or edit link grants the access you select; tenant policy may restrict it. This does not upload another Teams attachment or enable Microsoft coauthoring.</p><label>Access<select name="type"><option value="existing">Existing link, keep current permissions</option><option value="view">Create view link</option><option value="edit">Create edit link</option></select></label><label>New link scope<select name="scope"><option value="organization">People in your organization</option><option value="anonymous">Anyone with the link</option></select></label><button class="primary">Get OneDrive link</button><label>Link<input id="onedrive-share-link" readonly /></label>`;
	const choices =
		options.shareChoices ??
		(options.id === 'onedrive' && options.client?.share
			? null
			: [{ label: 'Existing link, keep permissions', options: { type: 'existing' } }]);
	if (choices) {
		content.innerHTML = `<p>Choose who can access this file.</p><label>Access<select name="choice">${choices.map((choice, index) => `<option value="${index}">${escape(choice.label)}</option>`).join('')}</select></label><button class="primary">Get link</button><label>Link<input id="onedrive-share-link" readonly /></label>`;
		content.querySelector('button').disabled = choices.length === 0;
	}
	if (unsaved)
		content.insertAdjacentHTML(
			'afterbegin',
			'<p class="cloud-share-unsaved" role="note">Your latest edits are only on this device. People with the link see the version in OneDrive until you save.</p>',
		);
	content.innerHTML = html(content.innerHTML);
	const feedback = cloudFormFeedback(content);
	content.onsubmit = (event) => {
		event.preventDefault();
		const button = content.querySelector('button');
		if (button.disabled) return;
		const link = content.querySelector('#onedrive-share-link');
		button.disabled = true;
		link.value = '';
		feedback.clear();
		void task(async () => {
			try {
				const data = new FormData(content);
				link.value = await cloud.share(
					await store.get(doc.id),
					choices
						? choices[Number(data.get('choice'))].options
						: { type: data.get('type'), scope: data.get('scope') },
				);
				feedback.done(
					message('OneDrive link ready. Copy it to share with the intended recipients.'),
				);
			} catch (error) {
				feedback.failed(
					error,
					message(
						'The OneDrive link could not be created. Check sign-in, sharing permissions and organization policy.',
					),
				);
			} finally {
				button.disabled = false;
			}
		});
	};
	choose(message('Share in OneDrive'), content);
}
