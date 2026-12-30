/**
 * What a request may read: the attached files, saved first so the assistant sees what is on
 * screen (a file showing the assistant's suggestions is read as last saved, and the suggestions
 * stay unsaved), as bounded text views without hidden workbook content unless the policy
 * includes it, text files attached as notes, and optionally the open Teams channel's recent
 * messages.
 */
import { inspect } from '../ai-operations.js';

export async function gatherContext({
	sessions,
	ids,
	notes = [],
	teams: client,
	channelId,
	maxChars = 150000,
	includeHidden = false,
}) {
	// Authorise and copy one channel snapshot before a file read can switch the active channel.
	const state = channelId && client?.getState();
	const teams =
		state && state.selectedChannelId === channelId
			? state.messages.slice(-50).map((m) => ({
					author: m.authorName,
					text: m.text,
					attachments: m.attachments.map((a) => ({ name: a.name, kind: a.kind })),
				}))
			: undefined;
	const docs = [],
		files = [];
	const list = [...ids];
	// Each file gets an equal share of what is left after the notes; a file that needs less
	// passes the rest on to the next.
	let left = maxChars - JSON.stringify(notes).length - 2000;
	if (left < 1000 * list.length && list.length)
		throw new Error('The attached notes leave no room for the files. Attach fewer files.');
	for (const [i, id] of list.entries()) {
		const doc = await sessions.forContext(id);
		if (!doc) continue;
		const { name, kind, revision, parent } = doc;
		docs.push({ id, name, kind, revision, parent });
		const content = await inspect(doc, Math.floor(left / (list.length - i)), { includeHidden });
		left -= JSON.stringify(content).length;
		files.push({ id, name, kind, revision, content });
	}
	const context = { files, teams, ...(notes.length ? { notes } : {}) };
	const source = JSON.stringify(context);
	if (source.length > maxChars)
		throw new Error('The attached files are too large. Attach fewer files.');
	return { docs, context: files.length || teams || notes.length ? context : null, source };
}
