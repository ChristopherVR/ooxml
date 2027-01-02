// SmartArt as entries of a shared workbook: the texts and their tree, and which of Office's
// built-in layouts, colours and styles it has. The definitions themselves are never taken from a
// peer: each peer has them in this package, loaded when the first diagram of someone else arrives.
// A diagram with a definition of its own, and what a file has beside the texts (pictures, a look
// of one node), stays with the peer whose file has it.
import type { PartSpec } from '../collab/keyed';
import { markEdited } from '../edit/smart-art-edited';
import { patchHidden } from '../edit/hidden';
import type { DrawingObject, SmartArtDefinitions, SmartArtNode, SmartArtObject } from '../model';
import { hasOnly, isAnchor, isOneOf, isRecord, sameJson } from './checks';
import { isXmlText } from './shape-grammar';

type Library = typeof import('ooxml-core/diagram/builtin');
let library: Library | undefined;
let loading: Promise<boolean> | undefined;

/** Loads the built-in definitions; false when that failed, to be tried again by a later diagram. */
const load = (): Promise<boolean> =>
	(loading ??= import('ooxml-core/diagram/builtin').then(
		(module) => {
			library = module;
			return true;
		},
		() => {
			loading = undefined;
			return false;
		},
	));

/** The load under way, after which the room is to be read again. */
export const pendingDiagrams = (): Promise<boolean> | undefined => (library ? undefined : loading);

const MAX_DIAGRAMS = 1000;
const MAX_NODES = 2000;
const MAX_TEXT = 32_767;

const isId = (v: unknown): v is string => typeof v === 'string' && /^[\w{}-]{1,64}$/.test(v);
const isUrn = (v: unknown): v is string =>
	typeof v === 'string' && /^urn:[\w:/.+%-]{1,250}$/.test(v);
/** Office numbers a second copy of a definition in one file: `...layout/default#1`. */
const plainId = (id: string | undefined): string | undefined => id?.replace(/#\d+$/, '');

/** Nodes in tree order: each parent stands before its children. */
function isTree(raw: unknown): raw is SmartArtNode[] {
	if (!Array.isArray(raw) || raw.length > MAX_NODES) return false;
	const seen = new Set<unknown>();
	return raw.every((node: unknown) => {
		if (
			!isRecord(node) ||
			!isId(node.id) ||
			seen.has(node.id) ||
			!hasOnly(node, {
				id: isId,
				text: (v) => isXmlText(v, MAX_TEXT),
				parentId: (v) => seen.has(v),
				nodeType: isOneOf('asst'),
			}) ||
			node.text === undefined
		)
			return false;
		seen.add(node.id);
		return true;
	});
}

interface SharedDiagram {
	kind: 'smartArt';
	anchor: SmartArtObject['anchor'];
	nodes: SmartArtNode[];
	layoutId: string;
	colorsId: string;
	quickStyleId: string;
	layoutFamily?: NonNullable<SmartArtObject['layoutFamily']>;
	name?: string;
	hidden?: true;
}

const REQUIRED = ['kind', 'anchor', 'nodes', 'layoutId', 'colorsId', 'quickStyleId'];
const isSharedDiagram = (raw: unknown): raw is SharedDiagram =>
	isRecord(raw) &&
	REQUIRED.every((key) => raw[key] !== undefined) &&
	hasOnly(raw, {
		kind: isOneOf('smartArt'),
		anchor: isAnchor,
		nodes: isTree,
		layoutId: isUrn,
		colorsId: isUrn,
		quickStyleId: isUrn,
		layoutFamily: (v) => typeof v === 'string' && /^[a-z]\w{0,31}$/i.test(v),
		name: (v) => isXmlText(v, 255),
		hidden: isOneOf(true),
	});

export const isDiagram = (drawing: DrawingObject): drawing is SmartArtObject =>
	drawing.kind === 'smartArt';

function encode(object: SmartArtObject): SharedDiagram | undefined {
	const { anchor, layoutId, colorsId, quickStyleId, layoutFamily, name, hidden } = object;
	const ids = new Set(object.nodes.map((node) => node.id));
	const out: unknown = JSON.parse(
		JSON.stringify({
			kind: 'smartArt',
			anchor,
			nodes: object.nodes.map(({ id, text, parentId, nodeType }) => ({
				id,
				text,
				// A file can name the point that stands for the whole diagram.
				parentId: ids.has(parentId ?? '') ? parentId : undefined,
				nodeType,
			})),
			layoutId: plainId(layoutId),
			colorsId: plainId(colorsId),
			quickStyleId: plainId(quickStyleId),
			layoutFamily,
			name,
			hidden: hidden || undefined,
		}),
	);
	return isSharedDiagram(out) ? out : undefined;
}

const IDENTITY = ['name', 'layoutId', 'colorsId', 'quickStyleId'] as const;

function definitionsOf(
	raw: SharedDiagram,
	local: SmartArtObject | undefined,
): SmartArtDefinitions | undefined {
	// One that is or was here, as before an undone deletion, keeps what it has (`adopt`).
	const mine = local && encode(local);
	if (mine && IDENTITY.every((key) => mine[key] === raw[key])) return local.definitions ?? {};
	if (!library) return void load();
	if (
		!library.findBuiltinSmartArtLayout(raw.layoutId) ||
		!library.findBuiltinSmartArtStyleDefinition('colors', raw.colorsId) ||
		!library.findBuiltinSmartArtStyleDefinition('style', raw.quickStyleId)
	)
		return undefined;
	return {
		layout: library.loadBuiltinSmartArtLayoutXml(raw.layoutId),
		colors: library.loadBuiltinSmartArtStyleDefinitionXml('colors', raw.colorsId),
		quickStyle: library.loadBuiltinSmartArtStyleDefinitionXml('style', raw.quickStyleId),
	};
}

export function diagramSpec(): PartSpec<SmartArtObject> {
	let left = MAX_DIAGRAMS;
	return {
		encode,
		decode: (raw, _refuse, local) => {
			if (left <= 0 || !isSharedDiagram(raw)) return undefined;
			const definitions = definitionsOf(raw, local);
			if (!definitions) return undefined;
			left--;
			const object: SmartArtObject = {
				...structuredClone(raw),
				definitions,
				inserted: true,
				notice: '',
				issues: [],
				sourceXml: '',
			};
			markEdited(object);
			return object;
		},
		natural: (raw) => (isRecord(raw) ? (raw.name as string | undefined) : undefined),
		adopt: (decoded, local) => {
			const before = local && encode(local);
			const now = encode(decoded)!;
			// The frame of the file keeps its name: nothing here renames a diagram.
			if (!before || before.name !== now.name) return;
			const { anchor, hidden, nodes, definitions } = decoded;
			const known = new Map(local.nodes.map((node) => [node.id, node]));
			for (const key of Object.keys(decoded)) delete decoded[key as keyof SmartArtObject];
			Object.assign(decoded, local, { anchor });
			if (!hidden) delete decoded.hidden;
			else decoded.hidden = true;
			if (before.hidden !== now.hidden && local.sourceXml)
				decoded.sourceXml = patchHidden(local.sourceXml, !!hidden);
			const changed = (['layoutId', 'colorsId', 'quickStyleId'] as const).filter(
				(key) => before[key] !== now[key],
			);
			if (
				!changed.length &&
				before.layoutFamily === now.layoutFamily &&
				sameJson(before.nodes, now.nodes)
			)
				return;
			// Formatted text stays where the words are the same.
			decoded.nodes = nodes.map((node) => {
				const mine = known.get(node.id);
				const root = node.parentId === undefined && mine?.parentId;
				return {
					...node,
					...(root && !known.has(root) && { parentId: root }),
					...(mine?.paragraphs && mine.text === node.text && { paragraphs: mine.paragraphs }),
				};
			});
			decoded.definitions = { ...local.definitions };
			for (const key of changed) {
				decoded[key] = now[key];
				const part = key.slice(0, -2) as keyof SmartArtDefinitions;
				decoded.definitions[part] = definitions![part]!;
			}
			if (now.layoutFamily) decoded.layoutFamily = now.layoutFamily;
			else delete decoded.layoutFamily;
			markEdited(decoded);
		},
		recall: true,
	};
}
