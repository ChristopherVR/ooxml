/**
 * Update Field for INCLUDETEXT and INCLUDEPICTURE, whose results come from another file. The editor
 * never opens the file a field names: the application's `fieldFileSource` does, if it set one, and
 * may answer with nothing. Loaded with the first update that has such a field and a source.
 */
import {
	loadIncludeFields,
	replacePictureImage,
	type DocumentModel,
	type IncludeField,
	type IncludeLoss,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { editorFields, markGenerated, type EditorField } from 'ooxml-core/docx/ui';
import { Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { bookmarkRanges } from './bookmark-commands';
import type { EditorLocale } from './localization';
import { docToModel, modelToDoc } from './model-adapter';
import { readReplacement } from './picture-change';
import { fitPicture } from './picture-commands';
import { pictureOf } from './picture-format-commands';
import { canReplaceImage, sourceAttrs } from './picture-image-edit';
import { schema } from './schema';

/** What an INCLUDETEXT or INCLUDEPICTURE field asks the application for. */
export interface WordFieldFileRequest {
	field: 'INCLUDETEXT' | 'INCLUDEPICTURE';
	/**
	 * The file as the document names it: a path, a network share or a web address. The document's
	 * author wrote it, so check it before opening anything.
	 */
	file: string;
}

/** Gives the bytes of a file that a field names, or nothing to leave the field as it is. */
export type WordFieldFileSource = (
	request: WordFieldFileRequest,
) => Uint8Array | undefined | Promise<Uint8Array | undefined>;

/** The most different files one update asks for, and their size together. */
const MAX_FILES = 64;
const MAX_TOTAL_BYTES = 64 * 1024 * 1024;

type Message = 'unread' | IncludeLoss;

const MESSAGES: Record<EditorLocale, Record<Message, string>> = {
	en: {
		unread: 'Fields keep their last result, because these files were not available or readable:',
		objects: 'Pictures and other objects of the included text are not shown.',
		notes: 'Notes and comments of the included text are not shown.',
		lists: 'Automatic list numbers and bullets of the included text are not shown.',
		styles: 'The included text uses styles that this document does not have.',
		links: 'Some links of the included text are left out.',
	},
	de: {
		unread:
			'Felder behalten ihr letztes Ergebnis, weil diese Dateien nicht verfügbar oder lesbar waren:',
		objects: 'Bilder und andere Objekte des eingefügten Textes werden nicht angezeigt.',
		notes: 'Fuß- und Endnoten sowie Kommentare des eingefügten Textes werden nicht angezeigt.',
		lists:
			'Automatische Listennummern und Aufzählungszeichen des eingefügten Textes werden nicht angezeigt.',
		styles: 'Der eingefügte Text verwendet Formatvorlagen, die dieses Dokument nicht enthält.',
		links: 'Einige Links des eingefügten Textes wurden weggelassen.',
	},
	es: {
		unread:
			'Los campos conservan su último resultado porque estos archivos no estaban disponibles o no se pudieron leer:',
		objects: 'No se muestran las imágenes ni otros objetos del texto incluido.',
		notes: 'No se muestran las notas ni los comentarios del texto incluido.',
		lists: 'No se muestran los números ni las viñetas automáticos del texto incluido.',
		styles: 'El texto incluido usa estilos que este documento no tiene.',
		links: 'Se han omitido algunos vínculos del texto incluido.',
	},
	fr: {
		unread:
			'Les champs conservent leur dernier résultat, car ces fichiers étaient indisponibles ou illisibles :',
		objects: 'Les images et autres objets du texte inclus ne sont pas affichés.',
		notes: 'Les notes et commentaires du texte inclus ne sont pas affichés.',
		lists: 'Les numéros et puces automatiques du texte inclus ne sont pas affichés.',
		styles: 'Le texte inclus utilise des styles absents de ce document.',
		links: 'Certains liens du texte inclus ont été omis.',
	},
	'zh-CN': {
		unread: '以下文件不可用或无法读取，因此域保留上次的结果：',
		objects: '未显示所包含文本中的图片和其他对象。',
		notes: '未显示所包含文本中的脚注、尾注和批注。',
		lists: '未显示所包含文本中的自动编号和项目符号。',
		styles: '所包含的文本使用了此文档没有的样式。',
		links: '已省略所包含文本中的部分链接。',
	},
};

/** What the update needs from the editor besides its text. */
export interface IncludedFilesHost {
	contentWidth(): number;
	newMediaPartName(contentType: string): string;
	stage(partName: string, part: PendingMediaPart): void;
}

type Result =
	| { kind: 'text'; blocks: DocumentModel['blocks'] }
	| { kind: 'picture'; picture: Awaited<ReturnType<typeof readReplacement>> };

interface Loaded {
	field: EditorField;
	include: IncludeField;
	result: Result;
}

/** The new results of the included files, ready to go into the document they were read for. */
export interface IncludedFiles {
	/** Puts the results in; `tr` must start from the document that was read. */
	apply(tr: Transaction, model: DocumentModel, host: IncludedFilesHost): void;
	/** What the user should know, once applied: files not read, and what their content lost. */
	message(): string | undefined;
}

/**
 * The fields of `doc` to update: unlocked, with a result in place, and with a file name written in
 * the instruction itself, not worked out by a field nested there. A field in another's result goes
 * with that result.
 */
function includeFields(
	doc: ProseMirrorNode,
	selected: readonly EditorField[] | undefined,
	parse: (instr: string) => IncludeField | undefined,
) {
	const fields = editorFields(doc);
	const chosen = selected && new Set(selected.map((field) => field.from));
	const nested = new Set(fields.flatMap((field) => (field.inCode ? [field.parent] : [])));
	const taken = new Map<number, IncludeField>();
	fields.forEach((field, index) => {
		for (let at = field.parent; at !== undefined; at = fields[at]!.parent) {
			if (taken.has(at) || fields[at]!.locked) return;
		}
		if (field.locked || field.inCode || !field.result || nested.has(index)) return;
		if (chosen && !chosen.has(field.from)) return;
		const include = parse(field.instr);
		if (include) taken.set(index, include);
	});
	return [...taken].map(([index, include]) => ({ field: fields[index]!, include }));
}

/** The content of bookmark `name` of a loaded document, or its whole body. */
function bookmarked(model: DocumentModel, name: string | undefined): DocumentModel {
	if (!name) return model;
	const doc = modelToDoc(model);
	const range = bookmarkRanges(doc).find((item) => item.name.toLowerCase() === name.toLowerCase());
	if (!range) throw new Error('No such bookmark.');
	const content = doc.slice(range.from, range.to).content;
	const first = content.firstChild;
	const blocks = first?.isInline ? schema.nodes.paragraph!.create(null, content) : content;
	return { ...model, blocks: docToModel(schema.node('doc', doc.attrs, blocks), model).blocks };
}

let serial = 0;

/** Asks `source` for the files of the fields to update; undefined when there are none. */
export async function loadIncludedFiles(
	doc: ProseMirrorNode,
	selected: readonly EditorField[] | undefined,
	source: WordFieldFileSource,
	target: DocumentModel,
	locale: EditorLocale,
): Promise<IncludedFiles | undefined> {
	const { includeField, includedBlocks } = await loadIncludeFields();
	const fields = includeFields(doc, selected, includeField);
	if (!fields.length) return undefined;
	const files = new Map<string, Uint8Array | undefined>();
	const unread = new Set<string>();
	const lost = new Set<IncludeLoss>();
	const loaded: Loaded[] = [];
	let remaining = MAX_TOTAL_BYTES;
	const read = async ({ kind, file }: IncludeField) => {
		const key = `${kind}:${file}`;
		if (!files.has(key)) {
			if (files.size >= MAX_FILES) return undefined;
			files.set(key, undefined);
			const field = kind === 'text' ? 'INCLUDETEXT' : 'INCLUDEPICTURE';
			const bytes = await source({ field, file });
			if (!(bytes instanceof Uint8Array) || !bytes.length || bytes.length > remaining)
				return undefined;
			remaining -= bytes.length;
			files.set(key, bytes);
		}
		return files.get(key);
	};
	for (const { field, include } of fields) {
		try {
			const bytes = await read(include);
			if (!bytes) throw new Error('No file.');
			let result: Result;
			if (include.kind === 'picture')
				result = {
					kind: 'picture',
					picture: await readReplacement(new Blob([bytes.slice()]), locale),
				};
			else {
				const { loadDocument } = await import('ooxml-core/docx/load');
				const { model } = await loadDocument(bytes.slice());
				const prefix = `inc${Date.now().toString(36)}-${serial++}-`;
				const copy = includedBlocks(bookmarked(model, include.bookmark), target, prefix);
				copy.lost.forEach((loss) => lost.add(loss));
				result = { kind: 'text', blocks: copy.blocks };
			}
			loaded.push({ field, include, result });
		} catch {
			// One damaged or refused file leaves its fields alone and does not stop the others.
			unread.add(include.file);
		}
	}
	return {
		apply(tr, model, host) {
			// Later fields first, so an edit never moves one still to be done.
			for (const item of loaded.sort((a, b) => b.field.from - a.field.from))
				if (
					!(item.result.kind === 'text'
						? putText(tr, item.field, item.result.blocks, model)
						: putPicture(tr, item, item.result.picture, host))
				)
					unread.add(item.include.file);
		},
		message() {
			const texts = MESSAGES[locale];
			const names = [...unread].map((name) => (name.length > 80 ? `${name.slice(0, 80)}…` : name));
			const more = names.length > 5 ? ', …' : '';
			const parts = [...lost].map((loss) => texts[loss]);
			if (names.length) parts.unshift(`${texts.unread} ${names.slice(0, 5).join(', ')}${more}`);
			return parts.length ? parts.join(' ') : undefined;
		},
	};
}

/** `blocks` as the result of `field`; false when the field's place cannot hold them. */
function putText(
	tr: Transaction,
	field: EditorField,
	blocks: DocumentModel['blocks'],
	model: DocumentModel,
): boolean {
	const { from, to } = field.result!;
	const nodes: ProseMirrorNode[] = [];
	modelToDoc({ ...model, blocks }).forEach((node) => void nodes.push(node));
	if (!nodes.length) return false;
	const $from = tr.doc.resolve(from);
	if (field.simple) {
		// A simple field holds its result inside one element: text of one paragraph, no more.
		const text = nodes.length === 1 && nodes[0]!.isTextblock ? nodes[0]!.textContent : '';
		const marks = tr.doc.nodeAt(from)?.marks;
		if (!text || !marks) return false;
		tr.replaceWith(from, to, schema.text(text, marks));
		return true;
	}
	// The markers' paragraphs take the first and the last paragraph of the content.
	const paragraph = () =>
		schema.nodes.paragraph!.create({
			id: `inc${Date.now().toString(36)}-edge${serial++}`,
		});
	if (!nodes[0]!.isTextblock) nodes.unshift(paragraph());
	if (!nodes.at(-1)!.isTextblock) nodes.push(paragraph());
	const $to = tr.doc.resolve(to);
	const container = $from.node(-1);
	if (container !== $to.node(-1)) return false;
	const at = $from.index(-1);
	if (nodes.some((node) => !container.canReplaceWith(at, at, node.type))) return false;
	const content = schema.nodes.doc!.create(null, nodes).content;
	markGenerated(tr, content).replace(from, to, new Slice(content, 1, 1));
	return true;
}

/** The new picture in place of the result's present one, else of the whole result. */
function putPicture(
	tr: Transaction,
	{ field, include }: Loaded,
	next: Awaited<ReturnType<typeof readReplacement>>,
	host: IncludedFilesHost,
): boolean {
	// A simple field's result is text; Word saves a picture in a complex field.
	if (field.simple) return false;
	const { from, to } = field.result!;
	let old: { node: ProseMirrorNode; pos: number } | undefined;
	tr.doc.nodesBetween(from, to, (node, pos) => {
		if (!old && pos >= from && canReplaceImage(node)) old = { node, pos };
		return !old;
	});
	const partName = host.newMediaPartName(next.part.contentType);
	const image = { partName, contentType: next.part.contentType };
	const size = fitPicture(next.widthPx, next.heightPx, host.contentWidth());
	if (old) {
		const { node, pos } = old;
		const kept = replacePictureImage(pictureOf(node), { ...next, ...image });
		// A crop belongs to the frame it was made in, so a cropped picture keeps that frame.
		const { widthPx, heightPx } = include.keepFormat || kept.pictureFill?.crop ? kept : size;
		tr.setNodeMarkup(pos, undefined, {
			...node.attrs,
			...sourceAttrs(node),
			...image,
			svgPartName: null,
			widthPx,
			heightPx,
			pictureFill: JSON.stringify(kept.pictureFill),
		});
	} else {
		const $from = tr.doc.resolve(from);
		if (!$from.sameParent(tr.doc.resolve(to))) return false;
		tr.replaceWith(from, to, schema.nodes.image!.create({ relId: '', ...image, ...size }));
	}
	host.stage(partName, next.part);
	return true;
}
