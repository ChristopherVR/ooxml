import type JSZip from 'jszip';
import { builtinStyleXml, stylesForApply } from './builtin-styles';
import { parseRunStyleCatalog } from './character-styles';
import { DEFAULT_STYLES_XML, defaultStyleCatalogs } from './default-styles';
import { orderChildren } from './element-order';
import { writeLatentStyles } from './latent-styles';
import type { DocumentModel } from './model';
import { documentPartPath, readDocumentRelationships } from './package-parts';
import { parseParagraphStyleCatalog, resolveParagraphFormatting } from './paragraph-styles';
import {
	patchStyleParagraph,
	patchStyleRun,
	setStyleAttribute,
	setStyleValue,
	styleChild,
} from './style-formatting-package';
import type { StyleMetadata } from './style-metadata';
import { patchTableStyle } from './style-table-write';
import {
	buildXml,
	children,
	elements,
	first,
	getW,
	makeW,
	parseXml,
	WORD_NS,
	type XmlElement,
} from './xml';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';

const STYLE_ORDER = [
	'name',
	'aliases',
	'basedOn',
	'next',
	'link',
	'autoRedefine',
	'hidden',
	'uiPriority',
	'semiHidden',
	'unhideWhenUsed',
	'qFormat',
	'locked',
	'personal',
	'personalCompose',
	'personalReply',
	'rsid',
	'pPr',
	'rPr',
	'tblPr',
	'trPr',
	'tcPr',
	'tblStylePr',
	'extLst',
];
const STYLES_PATH = 'word/styles.xml';

type Catalogs = Pick<
	DocumentModel,
	'paragraphStyles' | 'characterStyles' | 'tableStyles' | 'latentStyles'
>;
type StyleKind = 'paragraph' | 'character' | 'table';

function catalogStyles(catalogs: Catalogs, kind: StyleKind) {
	const entries = new Map<string, StyleMetadata>();
	if (kind === 'table') {
		for (const style of Object.values(catalogs.tableStyles?.styles ?? {}))
			entries.set(style.id, style);
		return entries;
	}
	for (const style of Object.values(catalogs.characterStyles?.styles ?? {}))
		if (style.type === kind) entries.set(style.id, style);
	if (kind === 'paragraph')
		for (const style of Object.values(catalogs.paragraphStyles?.styles ?? {}))
			entries.set(style.id, style);
	return entries;
}

function patchMetadata(
	node: XmlElement,
	next: StyleMetadata,
	prior: StyleMetadata | undefined,
	nextRun: StyleMetadata | undefined,
	priorRun: StyleMetadata | undefined,
): void {
	const value = <K extends keyof StyleMetadata>(key: K) =>
		next[key] !== prior?.[key]
			? next[key]
			: nextRun?.[key] !== priorRun?.[key]
				? nextRun?.[key]
				: next[key];
	for (const [key, local] of [
		['isDefault', 'default'],
		['customStyle', 'customStyle'],
	] as const) {
		const after = value(key);
		if (after !== prior?.[key]) setStyleAttribute(node, local, after);
	}
	for (const [key, local] of [
		['name', 'name'],
		['basedOn', 'basedOn'],
		['uiPriority', 'uiPriority'],
		['semiHidden', 'semiHidden'],
		['unhideWhenUsed', 'unhideWhenUsed'],
		['quickFormat', 'qFormat'],
		['locked', 'locked'],
	] as const) {
		const after = value(key);
		if (after !== prior?.[key]) setStyleValue(node, local, after);
	}
}

function patchCatalog(root: XmlElement, model: Catalogs, base_: Catalogs, kind: StyleKind): void {
	const next = catalogStyles(model, kind);
	const prior = catalogStyles(base_, kind);
	const existing = new Map(
		children(root, 'style')
			.filter((node) => getW(node, 'type') === kind)
			.map((node) => [getW(node, 'styleId'), node]),
	);
	for (const id of prior.keys()) {
		const node = existing.get(id);
		if (!next.has(id) && node) root.removeChild(node);
	}
	for (const [id, after] of next) {
		const before = prior.get(id);
		const nextRun = model.characterStyles?.styles[id];
		const priorRun = base_.characterStyles?.styles[id];
		if (
			JSON.stringify(after) === JSON.stringify(before) &&
			(kind !== 'paragraph' || JSON.stringify(nextRun) === JSON.stringify(priorRun))
		)
			continue;
		// A new built-in style starts from the definition Word 16 writes, then takes the edits.
		const seed = existing.has(id) ? undefined : builtinSeed(root, id, kind);
		const original = existing.get(id) ?? seed?.node;
		const node = original ?? makeW(root.ownerDocument, 'style');
		if (!original || seed) {
			if (!seed) {
				setStyleAttribute(node, 'styleId', id);
				setStyleAttribute(node, 'type', kind);
			}
			root.insertBefore(node, elements(root).find((child) => child.localName === 'extLst') ?? null);
		}
		const base: Catalogs = seed?.catalogs ?? base_;
		patchMetadata(
			node,
			after,
			original ? (seed ? catalogStyles(base, kind).get(id) : before) : undefined,
			kind === 'paragraph' ? nextRun : undefined,
			original && kind === 'paragraph' ? base.characterStyles?.styles[id] : undefined,
		);
		if (kind === 'table') {
			const table = model.tableStyles?.styles[id];
			if (table) patchTableStyle(node, table, original ? base.tableStyles?.styles[id] : undefined);
		} else {
			const p = kind === 'paragraph' ? model.paragraphStyles?.styles[id] : undefined;
			const oldP = original && kind === 'paragraph' ? base.paragraphStyles?.styles[id] : undefined;
			const oldRun = original ? (seed ? base.characterStyles?.styles[id] : priorRun) : undefined;
			if (p?.next !== oldP?.next) setStyleValue(node, 'next', p?.next);
			const link = p?.linkedStyle !== oldP?.linkedStyle ? p?.linkedStyle : nextRun?.linkedStyle;
			if (link !== (oldP?.linkedStyle ?? oldRun?.linkedStyle)) setStyleValue(node, 'link', link);
			const direction =
				p && (p.formatting.align === 'left' || p.formatting.align === 'right')
					? resolveParagraphFormatting(
							{ type: 'paragraph', id, style: id, runs: [] },
							model.paragraphStyles,
						).direction
					: undefined;
			patchStyleParagraph(
				node,
				p?.formatting,
				oldP?.formatting,
				p?.numbering,
				oldP?.numbering,
				direction,
			);
			patchStyleRun(
				node,
				nextRun?.formatting,
				oldRun?.formatting,
				nextRun?.eastAsiaLanguage,
				oldRun?.eastAsiaLanguage,
			);
		}
		orderChildren(node, STYLE_ORDER);
	}
}

function patchDefaults(root: XmlElement, model: Catalogs, base: Catalogs): void {
	const p = model.paragraphStyles?.docDefaults;
	const oldP = base.paragraphStyles?.docDefaults;
	const r = model.characterStyles;
	const oldR = base.characterStyles;
	const paragraphChanged = JSON.stringify(p ?? {}) !== JSON.stringify(oldP ?? {});
	const runChanged =
		JSON.stringify(r?.docDefaults ?? {}) !== JSON.stringify(oldR?.docDefaults ?? {}) ||
		r?.docDefaultsEastAsiaLanguage !== oldR?.docDefaultsEastAsiaLanguage;
	if (!paragraphChanged && !runChanged) return;
	const defaults = first(root, 'docDefaults') ?? makeW(root.ownerDocument, 'docDefaults');
	if (!defaults.parentNode) root.insertBefore(defaults, root.firstChild);
	if (runChanged)
		patchStyleRun(
			styleChild(defaults, 'rPrDefault'),
			r?.docDefaults,
			oldR?.docDefaults,
			r?.docDefaultsEastAsiaLanguage,
			oldR?.docDefaultsEastAsiaLanguage,
		);
	if (paragraphChanged) patchStyleParagraph(styleChild(defaults, 'pPrDefault'), p, oldP);
	orderChildren(defaults, ['rPrDefault', 'pPrDefault']);
}

function patchStyles(xml: string, model: Catalogs, base: Catalogs): string {
	const doc = parseXml(xml);
	const root = doc.documentElement;
	patchDefaults(root, model, base);
	writeLatentStyles(root, model.latentStyles, base.latentStyles);
	for (const kind of ['paragraph', 'character', 'table'] as const)
		patchCatalog(root, model, base, kind);
	return buildXml(doc);
}

export async function applyStyleCatalogs(
	zip: JSZip,
	model: DocumentModel,
	base?: DocumentModel,
): Promise<void> {
	const keys = ['paragraphStyles', 'characterStyles', 'tableStyles', 'latentStyles'] as const;
	if (!keys.some((key) => JSON.stringify(model[key]) !== JSON.stringify(base?.[key]))) return;
	const rels = await readDocumentRelationships(zip);
	const relatedPath = documentPartPath(rels, 'styles', '');
	const path = relatedPath || STYLES_PATH;
	const file = zip.file(path);
	const defaults = !base && model.paragraphStyles ? defaultStyleCatalogs() : undefined;
	const next = defaults ? { ...defaults, ...model } : model;
	const source =
		(await file?.async('string')) ??
		(defaults ? DEFAULT_STYLES_XML : `<w:styles xmlns:w="${WORD_NS}"/>`);
	zip.file(path, patchStyles(source, next, base ?? defaults ?? {}));
	if (!file) {
		await ensureContentTypeOverride(
			zip,
			path,
			'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
		);
		if (!relatedPath)
			await ensureDocumentRelationship(
				zip,
				'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
				'styles.xml',
			);
	}
	// Word can load this parallel catalog when it is present. Apply the same edits to its source.
	const effects = zip.file(
		documentPartPath(rels, 'stylesWithEffects', 'word/stylesWithEffects.xml'),
	);
	if (effects) zip.file(effects.name, patchStyles(await effects.async('string'), next, base ?? {}));
}

/** Defines built-in style `id`, which the saved package uses, where `model` lacks it. */
export async function applyUsedStyle(zip: JSZip, model: DocumentModel, id: string): Promise<void> {
	const styled = stylesForApply(model, model.latentStyles, id);
	if (styled) await applyStyleCatalogs(zip, styled, model);
}

/** The `w:style` Word 16 writes for a built-in style, imported for `root`, and its parsed form. */
function builtinSeed(root: XmlElement, id: string, kind: StyleKind) {
	const xml = builtinStyleXml(id);
	if (!xml?.includes(`w:type="${kind}"`)) return undefined;
	const wrapped = `<w:styles xmlns:w="${WORD_NS}">${xml}</w:styles>`;
	const source = first(parseXml(wrapped).documentElement as XmlElement, 'style')!;
	const catalogs: Catalogs = {
		paragraphStyles: parseParagraphStyleCatalog(wrapped),
		characterStyles: parseRunStyleCatalog(wrapped),
	};
	return { node: root.ownerDocument.importNode(source, true) as XmlElement, catalogs };
}
