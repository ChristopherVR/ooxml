import type { MailMergeData } from 'ooxml-core/docx/mail-merge';
import { readRecipientFile } from './recipient-data';
import { readRecipientDelimiter, type RecipientCsvDelimiter } from './recipient-preferences';

export interface RecipientReadRequest {
	file: File;
	delimiter: RecipientCsvDelimiter;
}

/** Parses local data off the editor thread where module workers are available. */
export function readLocalRecipients(file: File): Promise<MailMergeData> {
	const delimiter = readRecipientDelimiter();
	if (typeof Worker === 'undefined') return readRecipientFile(file, delimiter);
	let worker: Worker;
	try {
		worker = new Worker(new URL('./mailings-recipient-worker.js', import.meta.url), {
			type: 'module',
		});
	} catch {
		return readRecipientFile(file, delimiter);
	}
	return new Promise((resolve, reject) => {
		const finish = () => {
			clearTimeout(timeout);
			worker.terminate();
		};
		const timeout = setTimeout(() => {
			finish();
			reject(new Error('Reading recipients timed out.'));
		}, 60_000);
		worker.addEventListener(
			'error',
			(event) => {
				event.preventDefault();
				finish();
				// A host can block workers with CSP or compile the editor without worker support.
				void readRecipientFile(file, delimiter).then(resolve, reject);
			},
			{ once: true },
		);
		worker.addEventListener(
			'message',
			(event: MessageEvent<MailMergeData | null>) => {
				finish();
				if (event.data) resolve(event.data);
				else reject(new Error('Could not read recipients.'));
			},
			{ once: true },
		);
		worker.postMessage({ file, delimiter } satisfies RecipientReadRequest);
	});
}
