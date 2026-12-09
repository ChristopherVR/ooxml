// Small browser helpers of the Calendar app.

/** Offer text as a file download. Returns false when there is no DOM to do it in. */
export function downloadIcs(name: string, text: string): boolean {
	const doc = globalThis.document;
	if (!doc || typeof URL.createObjectURL !== 'function') return false;
	const link = doc.createElement('a');
	try {
		const url = URL.createObjectURL(new Blob([text], { type: 'text/calendar;charset=utf-8' }));
		try {
			link.href = url;
			link.download = name;
			doc.body.append(link);
			link.click();
		} finally {
			link.remove();
			setTimeout(() => URL.revokeObjectURL(url), 1000);
		}
		return true;
	} catch {
		return false;
	}
}
