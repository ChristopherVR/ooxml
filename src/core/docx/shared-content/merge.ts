// What two people made of one note, header or footer at the same time, as one: for a step session,
// where each change carries the whole story.
import * as Y from 'yjs';
import type { Block } from '../model';
import { readStory, writeStory } from './story-fragment';
import { isStory, sameStory, storyBlocks, takeStory, type StoryPart } from './story-model';

/**
 * `mine`, which takes paragraphs of `base` out, with those that somebody else wrote in since, without
 * the text they had: what `theirs` put there is then all that stays of them.
 */
function withWritten(
	base: readonly StoryPart[],
	mine: readonly StoryPart[],
	theirs: readonly StoryPart[],
): StoryPart[] {
	const result = [...mine];
	const held = new Set(mine.map(({ id }) => id));
	const others = new Map(theirs.map((part) => [part.id, part]));
	let last: string | undefined;
	for (const part of base) {
		const now = others.get(part.id);
		if (!held.has(part.id)) {
			if (part.kind === 'table' || !now || sameStory([part], [now])) continue;
			result.splice(result.findIndex(({ id }) => id === last) + 1, 0, { ...part, pieces: [] });
		}
		last = part.id;
	}
	return result;
}

/**
 * `theirs` with the changes from `base` to `mine` made in it, letter by letter. Undefined where one
 * of them is no story: they come from other editors. `undoes`: the change takes back an earlier one,
 * and with it nothing that somebody else wrote.
 */
export function mergeStories(
	base: unknown,
	mine: unknown,
	theirs: unknown,
	undoes = false,
): Block[] | undefined {
	if (!isStory(base) || !isStory(mine) || !isStory(theirs)) return undefined;
	const [from, wanted, now] = [takeStory(base), takeStory(mine), takeStory(theirs)];
	if (sameStory(from, now)) return [...mine];
	const textFor = (clientId: number) => {
		const doc = new Y.Doc();
		doc.clientID = clientId;
		return doc.getXmlFragment('story');
	};
	const [theirText, myText] = [textFor(1), textFor(2)];
	writeStory(theirText, from);
	Y.applyUpdate(myText.doc!, Y.encodeStateAsUpdate(theirText.doc!));
	// Several people can have written in it since, each in another place.
	writeStory(theirText, now, 1);
	writeStory(myText, undoes ? withWritten(from, wanted, now) : wanted);
	Y.applyUpdate(theirText.doc!, Y.encodeStateAsUpdate(myText.doc!));
	return storyBlocks(readStory(theirText));
}
