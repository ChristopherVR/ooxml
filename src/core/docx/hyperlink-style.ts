// Word's Hyperlink character style: the text of a new link takes it, that of a removed one loses it.
import { styleIdTaken, type StyleCatalogs } from './edit-styles';
import type { RunStyleCatalog } from './run-style-model';

/** Whether `styleId` names Word's built-in Hyperlink or FollowedHyperlink character style (#601). */
export function isHyperlinkStyle(
	styleId: string | undefined,
	catalog: RunStyleCatalog | undefined,
): boolean {
	if (!styleId) return false;
	const definition = catalog?.styles[styleId];
	if (definition?.customStyle) return false;
	const name = (definition?.name ?? styleId).toLowerCase();
	return name === 'hyperlink' || name === 'followedhyperlink';
}

/**
 * The id of the Hyperlink style of a document: its own, whose id a localized Word translates, else
 * the one Word gives it. Undefined when another style has that id.
 */
export function hyperlinkStyleId(catalogs: StyleCatalogs): string | undefined {
	const own = Object.values(catalogs.characterStyles?.styles ?? {}).find(
		(style) =>
			style.type === 'character' && !style.customStyle && style.name?.toLowerCase() === 'hyperlink',
	);
	if (own) return own.id;
	return styleIdTaken(catalogs, 'Hyperlink') ? undefined : 'Hyperlink';
}
