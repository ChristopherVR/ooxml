// What two people made of one note, header or footer at the same time, as one: for a step session,
// where each change carries the whole story.
import * as Y from 'yjs';
import type { Block } from '../model';
import { readStory, writeStory } from './story-fragment';
import { isStory, sameStory, storyBlocks, takeStory } from './story-model';

/**
 * `theirs` with the changes from `base` to `mine` made in it, letter by letter. Undefined where one
 * of them is no story: they come from other editors.
 */
export function mergeStories(base: unknown, mine: unknown, theirs: unknown): Block[] | undefined {
	if (!isStory(base) || !isStory(mine) || !isStory(theirs)) return undefined;
	if (sameStory(takeStory(base), takeStory(theirs))) return [...mine];
	const [first, second] = [new Y.Doc(), new Y.Doc()];
	[first.clientID, second.clientID] = [1, 2];
	const name = 'story';
	try {
		writeStory(first.getXmlFragment(name), takeStory(base));
		Y.applyUpdate(second, Y.encodeStateAsUpdate(first));
		writeStory(first.getXmlFragment(name), takeStory(theirs));
		writeStory(second.getXmlFragment(name), takeStory(mine));
		Y.applyUpdate(first, Y.encodeStateAsUpdate(second));
		return storyBlocks(readStory(first.getXmlFragment(name)));
	} finally {
		first.destroy();
		second.destroy();
	}
}
