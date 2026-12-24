import { mergeSnapshotValue, type SnapshotResolver } from '../../collab/merge-values';
import { mergeSpreadsheetText } from './merge-text';
import { isRecord } from './schema';

function note(entry: unknown) {
	if (
		!isRecord(entry) ||
		entry.threaded ||
		entry.replies ||
		entry.threadedXml ||
		entry.mentions ||
		entry.phonetic
	)
		return;
	const { text, richText, ...properties } = entry;
	return { text, runs: richText, properties };
}

/** Combines a new text with an independent format. A discussion stays whole:
 * merging arbitrary text offsets would disconnect mentions or phonetic guides. */
export const mergeNote: SnapshotResolver = (base, local, remote, path, issues) => {
	const before = note(base);
	const left = note(local);
	const right = note(remote);
	if (before && left && right) {
		const result = mergeSpreadsheetText(before, left, right);
		if (result) {
			const props = mergeSnapshotValue(
				before.properties,
				left.properties,
				right.properties,
				path,
				issues,
			);
			if (isRecord(props))
				return {
					value: { ...props, text: result.text, ...(result.runs && { richText: result.runs }) },
				};
		}
	}
	issues.push(`Concurrent changes to the same note or discussion overlap at ${path}.`);
	return { value: undefined };
};
