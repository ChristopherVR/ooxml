/**
 * What a request may read: the attached files, saved first so the assistant sees what is on
 * screen (a file showing the assistant's suggestions is read as last saved, and the suggestions
 * stay unsaved), as bounded text views without hidden workbook content unless the policy
 * includes it, text files attached as notes, and optionally the open Teams channel's recent
 * messages. A project stands for its files at the moment of the request. When everything does
 * not fit, relevance.js keeps the parts that match the question.
 */
import { fitContent, readContent, size } from './file-context.js';
import { cellsIn } from './sources.js';

/** The part of a file the user selected, in the terms its content uses, or undefined. */
function selectionOf({ kind }, view, selection) {
	if (kind === 'docx') {
		const at = (id) => view.paragraphs.findIndex((p) => p.id === id);
		const from = at(selection.from),
			to = at(selection.to);
		if (from < 0 || to < from) return;
		const paragraphIds = view.paragraphs.slice(from, to + 1).map((p) => p.id);
		// A long selection is whole paragraphs, which are in the content already.
		return { paragraphIds, ...(selection.text.length <= 4000 && { text: selection.text }) };
	}
	if (kind === 'xlsx') return { sheetIndex: selection.sheetIndex, range: selection.range };
	if (kind === 'pptx') {
		const { slideIndex, elementIds } = selection;
		return { slideIndex, ...(elementIds?.length && { elementIds }) };
	}
	return { pageId: selection.pageId, shapeIds: selection.shapeIds };
}

/** Tells whether a part of a file is selected; `list` is a sheet index for cells. */
function selectedPart(kind, part) {
	if (!part) return () => () => false;
	if (kind === 'xlsx') {
		const inside = cellsIn(part.range);
		return (sheetIndex) =>
			sheetIndex === part.sheetIndex ? (cell) => inside(cell.address) : () => false;
	}
	if (kind === 'docx') {
		const ids = new Set(part.paragraphIds);
		return () => (paragraph) => ids.has(paragraph.id);
	}
	if (kind === 'pptx') return () => (slide) => slide.index === part.slideIndex;
	return () => (page) => page.id === part.pageId;
}

/** Cuts the files to `left` characters in all, by what matters to the question. */
async function fitAll(files, left, prompt) {
	const { cellRanks, ranks, scorer, shares, textOf } = await import('./relevance.js');
	const parts = ({ doc, content: { view } }) =>
		doc.kind === 'xlsx'
			? view.sheets.flatMap((s) => s.cells)
			: (view.paragraphs ?? view.slides ?? view.pages);
	const texts = files.map((file) => parts(file).map(textOf));
	const score = scorer(prompt, texts.flat());
	const share = shares(
		files.map(({ doc, content, part }, i) => ({
			id: doc.id,
			// One more than its JSON: the cut counts a comma after every part.
			size: size(content.view) + 1,
			matches: Boolean(part) || texts[i].some((text) => score(text) > 0),
		})),
		left,
	);
	return files.map(({ doc, content, part }) => {
		const selected = selectedPart(doc.kind, part);
		const rank =
			doc.kind === 'xlsx'
				? (cells, sheetIndex) => cellRanks(cells, score, selected(sheetIndex))
				: (list) => ranks(list, score, selected());
		return fitContent(doc.kind, content, share.get(doc.id), rank);
	});
}

export async function gatherContext({
	sessions,
	ids,
	notes = [],
	projects = [],
	names,
	selection,
	prompt = '',
	teams: client,
	channelId,
	maxChars = 150000,
	includeHidden = false,
	signal,
	onProgress,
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
	const chosen = new Set(ids);
	const list = [...new Set([...chosen, ...projects.flatMap((p) => p.files)])];
	const groups = projects.map(({ name }) => name);
	// Some room for the ids, names and revisions around each file's content.
	let left = maxChars - size(notes) - size(groups) - 2000 - 200 * Math.max(0, list.length - 10);
	if (left < 1000 * list.length && list.length)
		throw new Error(
			projects.length
				? 'There is not enough room for all of these files. Attach fewer files, or a smaller project.'
				: 'The attached notes leave no room for the files. Attach fewer files.',
		);
	const read = [],
		unread = [];
	for (const [i, id] of list.entries()) {
		signal?.throwIfAborted();
		if (list.length > 1) onProgress?.(i + 1, list.length);
		try {
			const doc = await sessions.forContext(id);
			if (!doc) continue;
			const content = await readContent(doc, { includeHidden });
			const part = selection?.id === id ? selectionOf(doc, content.view, selection) : undefined;
			read.push({ doc, content, part });
		} catch (error) {
			// One damaged file must not stop a question about the rest of its project.
			if (chosen.has(id)) throw error;
			unread.push(names?.get(id) ?? 'a file');
		}
	}
	const whole =
		read.every(({ content }) => !content.unread) &&
		read.reduce((sum, { content }) => sum + size(content.view), 0) <= left;
	const contents = whole
		? read.map(({ content }) => content.view)
		: await fitAll(read, left, prompt);
	const docs = read.map(({ doc: { id, name, kind, revision, parent } }) => ({
		id,
		name,
		kind,
		revision,
		parent,
	}));
	const files = read.map(({ doc: { id, name, kind, revision }, part }, i) => ({
		id,
		name,
		kind,
		revision,
		...(part && { selection: part }),
		content: contents[i],
	}));
	const context = {
		...(groups.length ? { projects: groups } : {}),
		files,
		...(unread.length ? { unread } : {}),
		teams,
		...(notes.length ? { notes } : {}),
	};
	const source = JSON.stringify(context);
	if (source.length > maxChars)
		throw new Error('The attached files are too large. Attach fewer files.');
	return {
		docs,
		context: files.length || unread.length || teams || notes.length ? context : null,
		source,
		unread,
		partial: !whole,
	};
}
