/**
 * Word's built-in styles that a document has not defined yet (latent styles): which ones Word
 * offers in its style lists, and the definitions Word 16 writes when one is first applied
 * (`builtin-style-definitions.generated.ts`, captured from Word).
 */
import {
	BUILTIN_STYLE_DEFINITIONS,
	WORD_LATENT_STYLES,
} from './builtin-style-definitions.generated';
import { parseRunStyleCatalog } from './character-styles';
import type { StyleCatalogs } from './edit-styles';
import type { DocumentProtection } from './form-field-model';
import { readLatentStyles, type LatentStyles } from './latent-styles';
import { createListDefinition } from './numbering-editing';
import type { NumberingCatalog } from './numbering-model';
import { parseNumberingLevel } from './numbering-parse';
import { parseParagraphStyleCatalog } from './paragraph-styles';
import type { StyleMetadata } from './style-metadata';
import { parseXml, WORD_NS, type XmlElement } from './xml';

/** A latent style Word lists: its metadata as the document's latent settings give it. */
export interface LatentStyleChoice extends StyleMetadata {
	kind: 'paragraph' | 'character';
}

type Definitions = Pick<StyleCatalogs, 'paragraphStyles' | 'characterStyles'>;
type Install = { numberingToInstall?: NumberingCatalog };
// Native Word 16 writes these style and single-level numbering definitions together.
const listStyles = (['decimal', 'bullet'] as const).flatMap((format) => {
	const kind = format === 'bullet' ? 'Bullet' : 'Number';
	const text = format === 'bullet' ? '\uf0b7' : '%1.';
	return [1, 2, 3, 4, 5].map((level) => ({
		id: level === 1 ? `List${kind}` : `List${kind}${level}`,
		name: level === 1 ? `List ${kind}` : `List ${kind} ${level}`,
		indent: level * 360,
		format,
		text,
	}));
});
// The plain List family uses indentation but carries no numbering or marker.
const plainListStyles = [1, 2, 3, 4, 5].map((level) => ({
	id: level === 1 ? 'List' : `List${level}`,
	name: level === 1 ? 'List' : `List ${level}`,
	indent: level * 360,
}));
const listStyleEntries = [...listStyles, ...plainListStyles];
const entries = [
	...Object.values(BUILTIN_STYLE_DEFINITIONS),
	...listStyleEntries.map((style) => {
		const { id, name, indent } = style;
		const paragraphProperties =
			'format' in style
				? '<w:numPr><w:numId w:val="1"/></w:numPr>'
				: `<w:ind w:left="${indent}" w:hanging="360"/>`;
		return {
			id,
			xml: [
				`<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:pPr>${paragraphProperties}<w:contextualSpacing/></w:pPr></w:style>`,
			],
		};
	}),
];

function nativeListLevel({ id, indent, format, text }: (typeof listStyles)[number]) {
	const markerFont =
		format === 'bullet'
			? '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr>'
			: '';
	const xml = `<w:lvl xmlns:w="${WORD_NS}" w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${format}"/><w:pStyle w:val="${id}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="${indent}"/></w:tabs><w:ind w:left="${indent}" w:hanging="360"/></w:pPr>${markerFont}</w:lvl>`;
	return parseNumberingLevel(parseXml(xml).documentElement as XmlElement);
}

const wrap = (xml: readonly string[]) =>
	`<w:styles xmlns:w="${WORD_NS}">${xml.join('')}</w:styles>`;
const defined = (catalogs: Definitions, id: string) =>
	Boolean(catalogs.paragraphStyles?.styles[id] ?? catalogs.characterStyles?.styles[id]);

let parsed: Map<string, LatentStyleChoice> | undefined;
/** Each built-in style's own definition, by id. */
function builtins(): Map<string, LatentStyleChoice> {
	if (parsed) return parsed;
	parsed = new Map();
	for (const { id, xml } of entries) {
		const own = xml.find((style) => style.includes(`w:styleId="${id}"`))!;
		const catalog = parseRunStyleCatalog(wrap([own]));
		const style = catalog.styles[id]!;
		const {
			formatting: _f,
			type,
			linkedStyle: _l,
			eastAsiaLanguage: _e,
			bidiLanguage: _b,
			...metadata
		} = style;
		parsed.set(id, { ...metadata, kind: type === 'character' ? 'character' : 'paragraph' });
	}
	return parsed;
}

let wordLatent: LatentStyles | undefined;
/** The document's latent table, or Word 16's for a document without one. */
const latentOf = (latent: LatentStyles | undefined): LatentStyles =>
	latent ??
	(wordLatent ??= readLatentStyles(
		parseXml(
			wrap([
				WORD_LATENT_STYLES.replace(
					'</w:latentStyles>',
					listStyleEntries
						.map(
							({ name }) =>
								`<w:lsdException w:name="${name}" w:semiHidden="1" w:unhideWhenUsed="1"/>`,
						)
						.join('') + '</w:latentStyles>',
				),
			]),
		).documentElement as XmlElement,
	)!);

/** The document's latent settings for a built-in style name (an exception, else the defaults). */
function latentSettings(latent: LatentStyles, name: string) {
	const exception = latent.exceptions.find(
		(entry) => entry.name.toLowerCase() === name.toLowerCase(),
	);
	return { ...latent.defaults, ...exception };
}

/** Whether the document's latent table locks built-in style `id` (`w:locked`, ECMA-376 17.7.4.5). */
export function latentStyleLocked(latent: LatentStyles | undefined, id: string): boolean {
	const name = builtins().get(id)?.name;
	return name !== undefined && latentSettings(latentOf(latent), name).locked === true;
}

/** The latent table with the built-in styles of `locks` locked (true) or unlocked (false). */
export function latentWithLocks(
	latent: LatentStyles | undefined,
	locks: ReadonlyMap<string, boolean>,
): LatentStyles {
	const base = latentOf(latent);
	const names = new Map(
		[...locks].map(([id, locked]) => [(builtins().get(id)?.name ?? id).toLowerCase(), locked]),
	);
	const exceptions = base.exceptions.map((entry) => {
		const name = entry.name.toLowerCase();
		const locked = names.get(name);
		if (locked === undefined) return entry;
		names.delete(name);
		return { ...entry, locked };
	});
	for (const id of locks.keys()) {
		const name = builtins().get(id)?.name;
		const locked = name && names.get(name.toLowerCase());
		if (name && typeof locked === 'boolean') exceptions.push({ name, locked });
	}
	return { ...base, exceptions };
}

/**
 * The built-in styles the document has not defined that Word lists, by the document's
 * `w:latentStyles` table (Word 16's for a document without one): a semi-hidden latent style is
 * left out, except that Word offers Heading n+1 once Heading n is defined. Locked ones are left
 * out too while the document's formatting protection is enforced.
 */
export function latentStyleChoices(
	catalogs: Definitions & { protection?: DocumentProtection },
	latent: LatentStyles | undefined,
): LatentStyleChoice[] {
	const choices: LatentStyleChoice[] = [];
	for (const [id, own] of builtins()) {
		if (own.hidden || defined(catalogs, id)) continue;
		const settings = latentSettings(latentOf(latent), own.name ?? id);
		const heading = /^Heading(\d)$/.exec(id);
		const previousUsed = heading && defined(catalogs, `Heading${Number(heading[1]) - 1}`);
		if (settings.semiHidden && !previousUsed) continue;
		// Locked styles are not offered while formatting protection is enforced.
		if (settings.locked && catalogs.protection?.enforced && catalogs.protection.formatting)
			continue;
		const { uiPriority: _uiPriority, quickFormat: _quickFormat, ...rest } = own;
		choices.push({
			...rest,
			...(settings.locked !== undefined && { locked: settings.locked }),
			...(settings.uiPriority !== undefined && { uiPriority: settings.uiPriority }),
			...(settings.qFormat !== undefined && { quickFormat: settings.qFormat }),
		});
	}
	return choices;
}

/**
 * The catalogs after the user applies style `id`, as Word changes them: a latent built-in style
 * is created with the definitions Word 16 writes (and any it is based on or linked to that the
 * document lacks), with the document's latent priority and gallery setting; a semi-hidden style
 * marked `w:unhideWhenUsed` is unhidden. Undefined when nothing changes or `id` is unknown.
 */
export function stylesForApply<T extends Definitions>(
	catalogs: T,
	latent: LatentStyles | undefined,
	id: string,
	numbering?: NumberingCatalog,
): (T & Install) | undefined {
	const existing = catalogs.paragraphStyles?.styles[id] ?? catalogs.characterStyles?.styles[id];
	if (existing) {
		if (!existing.semiHidden || !existing.unhideWhenUsed) return undefined;
		return withMetadata(catalogs, id, { semiHidden: undefined });
	}
	const entry = entries.find((item) => item.id === id);
	if (!entry) return undefined;
	const listStyle = listStyles.find((style) => style.id === id);
	const list = listStyle
		? createListDefinition(numbering, [nativeListLevel(listStyle)])
		: undefined;
	const xml = wrap(
		entry.xml
			.map((style) =>
				list ? style.replace('<w:numId w:val="1"/>', `<w:numId w:val="${list.numId}"/>`) : style,
			)
			.filter((style) => !defined(catalogs, /w:styleId="([^"]+)"/.exec(style)![1]!)),
	);
	const paragraphs = parseParagraphStyleCatalog(xml);
	const runs = parseRunStyleCatalog(xml);
	const installed: T & Install = {
		...catalogs,
		...(list && { numberingToInstall: onlyNewList(list.catalog, String(list.numId)) }),
		paragraphStyles: {
			...(catalogs.paragraphStyles ?? paragraphs),
			styles: { ...catalogs.paragraphStyles?.styles, ...paragraphs.styles },
		},
		characterStyles: {
			...(catalogs.characterStyles ?? runs),
			styles: { ...catalogs.characterStyles?.styles, ...runs.styles },
		},
	};
	const own = builtins().get(id)!;
	const settings = latentSettings(latentOf(latent), own.name ?? id);
	const unhideWhenUsed = settings.unhideWhenUsed ?? own.unhideWhenUsed;
	return withMetadata(installed, id, {
		uiPriority: settings.uiPriority ?? own.uiPriority,
		quickFormat: settings.qFormat ?? own.quickFormat,
		unhideWhenUsed,
		semiHidden: unhideWhenUsed ? undefined : (settings.semiHidden ?? own.semiHidden),
	});
}

/** The style edit owns only this pair; unrelated list commands retain their own catalog entries. */
function onlyNewList(catalog: NumberingCatalog, id: string): NumberingCatalog {
	const num = catalog.nums[id]!;
	const abstract = catalog.abstractNums[num.abstractNumId]!;
	return {
		nums: { [id]: num },
		abstractNums: { [abstract.id]: { ...abstract, singleLevel: true } },
		warnings: [],
	};
}

/** `catalogs` with metadata of style `id` (in both catalogs) replaced; undefined values removed. */
export function withMetadata<T extends Definitions>(
	catalogs: T,
	id: string,
	changes: Partial<
		Record<'uiPriority' | 'quickFormat' | 'unhideWhenUsed' | 'semiHidden' | 'locked', unknown>
	>,
): T {
	const patch = <S extends StyleMetadata>(style: S | undefined): S | undefined => {
		if (!style) return undefined;
		const next = { ...style } as Record<string, unknown>;
		for (const [key, value] of Object.entries(changes))
			if (value === undefined || value === false) delete next[key];
			else next[key] = value;
		return next as S;
	};
	const paragraph = patch(catalogs.paragraphStyles?.styles[id]);
	const run = patch(catalogs.characterStyles?.styles[id]);
	return {
		...catalogs,
		...(paragraph &&
			catalogs.paragraphStyles && {
				paragraphStyles: {
					...catalogs.paragraphStyles,
					styles: { ...catalogs.paragraphStyles.styles, [id]: paragraph },
				},
			}),
		...(run &&
			catalogs.characterStyles && {
				characterStyles: {
					...catalogs.characterStyles,
					styles: { ...catalogs.characterStyles.styles, [id]: run },
				},
			}),
	};
}

/** The `w:style` element Word 16 writes for built-in style `id` (or a style it brings along). */
export function builtinStyleXml(id: string): string | undefined {
	for (const entry of Object.values(BUILTIN_STYLE_DEFINITIONS))
		for (const xml of entry.xml) if (xml.includes(`w:styleId="${id}"`)) return xml;
	return undefined;
}
