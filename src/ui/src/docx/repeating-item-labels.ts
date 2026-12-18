import type { SectionItemEdit } from 'ooxml-core/docx/ui';
import { translate, translateTemplate, type EditorLocale } from './localization';

const LABELS = {
	before: 'Insert {item} Before',
	after: 'Insert {item} After',
	delete: 'Delete {item}',
} as const;

/** The command's name: the section's own word for its items, or "Item". */
export const repeatingItemLabel = (
	locale: EditorLocale,
	edit: SectionItemEdit,
	title: string | undefined,
): string => translateTemplate(locale, LABELS[edit], { item: title || translate(locale, 'Item') });
