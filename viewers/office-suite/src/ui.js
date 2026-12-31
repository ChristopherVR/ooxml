import { reportSuiteError } from './errors.js';
import { literalSearch } from './search-text.js';

/** The apps, with the maturity each one declares on its own site. */
export const apps = [
	{ id: 'docx', name: 'Word', letter: 'W', color: '#185abd' },
	{ id: 'xlsx', name: 'Excel', letter: 'X', color: '#107c41' },
	{ id: 'pptx', name: 'PowerPoint', letter: 'P', color: '#c43e1c' },
	{ id: 'vsdx', name: 'Visio', letter: 'V', color: '#3955a3' },
];
export const teamsApp = { id: 'teams', name: 'Teams', letter: 'T', color: '#6264a7', tag: 'Beta' };
/** A maturity tag, or nothing for an app without one. */
export const tag = (label) =>
	label ? `<i class="app-tag" data-tone="${label.toLowerCase()}">${label}</i>` : '';
export const $ = (id) => document.getElementById(id);
export const escape = (value) => String(value).replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
export function highlighted(text, term) {
	if (!term || term.length > 256) return escape(text);
	const index = text.search(literalSearch(term));
	if (index < 0) return escape(text);
	const end = index + term.length;
	return (
		escape(text.slice(0, index)) +
		'<mark>' +
		escape(text.slice(index, end)) +
		'</mark>' +
		escape(text.slice(end))
	);
}
export const badge = (kind) => {
	const a = apps.find((a) => a.id === kind);
	return `<span class="app-badge" aria-hidden="true" style="--app:${a?.color ?? teamsApp.color}">${a?.letter ?? teamsApp.letter}</span>`;
};
let noticeTimer;
/**
 * A message in the suite's status line. Home, Chat and Teams show the line in the footer. Inside a
 * document it is a notice over the document (site/workspace-document.css): progress stays until
 * the next message, anything else long enough to read. `Ready` and `quiet` messages, whose text is
 * on screen already (the save state, the errors panel), are only announced.
 */
export function notify(message, { fileStatus = false, quiet = fileStatus } = {}) {
	if (message instanceof Error) return reportSuiteError(message);
	const status = $('status');
	clearTimeout(noticeTimer);
	status.toggleAttribute('data-file', fileStatus);
	status.textContent = message;
	if (quiet || message === 'Ready') return delete status.dataset.notice;
	const progress = /(?:\.{3}|\u2026)$/u.test(message);
	status.dataset.notice = progress ? 'progress' : 'message';
	if (!progress)
		noticeTimer = setTimeout(() => delete status.dataset.notice, 4000 + 60 * message.length);
}
export function task(fn) {
	return Promise.resolve()
		.then(fn)
		.catch((error) => reportSuiteError(error));
}
export function download(doc) {
	let url;
	try {
		url = URL.createObjectURL(new Blob([doc.bytes]));
		const a = document.createElement('a');
		a.href = url;
		a.download = doc.name;
		a.click();
	} catch (cause) {
		if (url) URL.revokeObjectURL(url);
		throw new Error('The browser could not start the download. Try downloading the file again.', {
			cause,
		});
	}
	setTimeout(() => URL.revokeObjectURL(url), 30000);
}
export function choose(title, content) {
	const dialog = $('dialog');
	$('dialog-title').textContent = title;
	$('dialog-content').replaceChildren(content);
	dialog.showModal();
	return dialog;
}
