/**
 * Optional parts that the reader refuses, because text stands in front of their markup.
 *
 * A deck opens without its comments, notes or theme variants, so such a part is treated as absent
 * and named in a warning. A save must not take "absent" for "deleted": it asks here whether a part
 * is refused, and then leaves the part, its relationship and its content type as they are. New
 * notes or comments go to a new part instead, and the old bytes stay in that file without a
 * relationship. The answer comes from the part itself, so it also holds for a copy of it.
 *
 * @module refused-parts
 */
import type { CompatibilityWarningInput } from '../../services/PptxCompatibilityService';
import type { XmlObject } from '../../types';
import { MODERN_COMMENT_RELATIONSHIP } from '../../utils/modern-comment-xml';
import type { PptxSaveState } from '../builders/PptxSaveSessionBuilder';
import { readPartText, startsWithMarkup } from './load-part-reader';

type PartStore = Parameters<typeof readPartText>[0];

/** Whether the package holds the part, but the reader refuses it. */
export async function isRefusedPart(zip: PartStore, path: string): Promise<boolean> {
	return !startsWithMarkup((await readPartText(zip, path, true)) ?? '');
}

/** The text of a part that the deck can do without; `refused` is called when it is not markup. */
export async function readOptionalPartText(
	zip: PartStore,
	path: string,
	refused?: (path: string) => void,
): Promise<string | undefined> {
	const text = await readPartText(zip, path, true);
	if (text === undefined || startsWithMarkup(text)) return text;
	refused?.(path);
	return undefined;
}

export function refusedPartWarning(
	path: string,
	when: 'load' | 'save',
	slideId?: string,
): CompatibilityWarningInput {
	return {
		code: when === 'load' ? 'OPTIONAL_PART_NOT_READ' : 'SAVE_UNREAD_PART_KEPT',
		message:
			when === 'load'
				? 'A part does not start with markup and was not read. A save leaves it in the file unless new content takes its place.'
				: path.toLowerCase().includes('authors')
					? 'The list of comment authors could not be read. It was kept, and the names of new authors were not saved.'
					: 'A part could not be read. New content was saved in a new part, and the old part stays in this file unused.',
		scope: when === 'save' ? 'save' : slideId ? 'slide' : 'presentation',
		...(slideId && { slideId }),
		xmlPath: path,
	};
}

export interface KeptCommentParts {
	legacy?: string;
	modern?: string;
}

/** Marks the comment parts of a slide that the reader refuses as in use by this save. */
export async function keepRefusedCommentParts(
	zip: PartStore,
	relationships: readonly XmlObject[],
	resolve: (target: string) => string,
	saveState: PptxSaveState,
): Promise<KeptCommentParts> {
	const kept: KeptCommentParts = {};
	for (const relationship of relationships) {
		const type = String(relationship?.['@_Type'] ?? '');
		const target = String(relationship?.['@_Target'] ?? '').trim();
		const modern = type === MODERN_COMMENT_RELATIONSHIP;
		if (!target || !(modern || /\/comments$/iu.test(type) || /comments\/comment/iu.test(target)))
			continue;
		const path = resolve(target);
		if (!(await isRefusedPart(zip, path))) continue;
		const format = modern ? 'modern' : 'legacy';
		saveState.keepCommentPath(format, path);
		kept[format] = path;
	}
	return kept;
}
