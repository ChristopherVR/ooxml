/** Every text of `<office-ui-cloud-link>`; `{provider}` is the storage's name. */
export interface OfficeCloudLinkLabels {
	heading: string;
	/** Name of the field that takes a sharing link, and of the one that takes any reference. */
	link: string;
	reference: string;
	/** Where the link comes from. */
	linkHint: string;
	/** Before the list of applications whose files open. */
	opens: string;
	/** What saving does; `live` when edits save by themselves. */
	saves: string;
	live: string;
	open: string;
	cancel: string;
	close: string;
	opening: string;
	openingPercent: string;
	missing: string;
	invalid: string;
	failed: string;
	/** The storage is not connected. */
	disconnected: string;
	disconnectedText: string;
	device: string;
}

export const DEFAULT_CLOUD_LINK_LABELS: OfficeCloudLinkLabels = {
	heading: 'Open from {provider}',
	link: '{provider} sharing link',
	reference: 'File link or reference',
	linkHint: 'In {provider}, choose Share, then Copy link.',
	opens: 'Opens',
	saves: 'Save updates the same file.',
	live: 'Edits save as you work, and changes by others appear.',
	open: 'Open',
	cancel: 'Cancel',
	close: 'Close',
	opening: 'Opening from {provider}',
	openingPercent: 'Opening from {provider} ({percent}%)',
	missing: 'Paste a link to the file first.',
	invalid: 'This is not a link. Copy the whole address, starting with https://.',
	failed: '{provider} could not open this file. Check sign-in, the link and your access.',
	disconnected: '{provider} is not connected',
	disconnectedText:
		'Your host or administrator turns on Microsoft sign-in. You can still open files from this device.',
	device: 'Open from this device',
};
