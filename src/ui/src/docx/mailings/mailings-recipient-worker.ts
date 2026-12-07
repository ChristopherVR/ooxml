import { readRecipientFile } from './recipient-data';
import type { RecipientReadRequest } from './recipient-file';

self.addEventListener(
	'message',
	(event: MessageEvent<RecipientReadRequest>) => {
		// Only the page that created this worker may send it files.
		if (event.origin && event.origin !== self.location.origin) return;
		const { file, delimiter } = event.data;
		void readRecipientFile(file, delimiter).then(
			(data) => self.postMessage(data),
			() => self.postMessage(null),
		);
	},
	{ once: true },
);
