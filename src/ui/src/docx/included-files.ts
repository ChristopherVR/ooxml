/**
 * Update Field for INCLUDETEXT and INCLUDEPICTURE, whose results come from another file. The editor
 * never opens the file a field names: the application's `fieldFileSource` does, if it set one, and
 * may answer with nothing. Loaded with the first update that has such a field and a source.
 */
import {
	loadIncludeFields,
	type DocxLoadLimits,
	replacePictureImage,
	type DocumentModel,
	type IncludeField,
	type IncludeLoss,
	type PendingMediaPart,
} from 'ooxml-core/docx';
import { editorFields, markGenerated, type EditorField } from 'ooxml-core/docx/ui';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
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
/** The most content one update reads from its files and puts in, together (`contentSize`). */
const MAX_TOTAL_RUNS = 400_000;

/** Why a field keeps its result: no file, a limit of the update, or a place that cannot hold it. */
type Kept = 'unread' | 'limit' | 'place';
type Message = Kept | IncludeLoss;

/** The update reached one of its limits. */
class LimitError extends Error {}

const MESSAGES: Record<EditorLocale, Record<Message, string>> = {
	en: {
		unread: 'Fields keep their last result, because these files were not available or readable:',
		limit:
			'Fields keep their last result, because this update reached its limit for included files at:',
		place: 'Fields keep their last result, because the new content does not fit in their place:',
		objects: 'Pictures and other objects of the included text are not shown.',
		notes: 'Notes and comments of the included text are not shown.',
		lists: 'Automatic list numbers and bullets of the included text are not shown.',
		styles: 'The included text uses styles that this document does not have.',
		links: 'Some links of the included text are left out.',
		sections: 'Headers, footers and section settings of the included file are left out.',
	},
	de: {
		unread:
			'Felder behalten ihr letztes Ergebnis, weil diese Dateien nicht verfügbar oder lesbar waren:',
		limit:
			'Felder behalten ihr letztes Ergebnis, weil diese Aktualisierung ihr Limit für eingefügte Dateien erreicht hat bei:',
		place: 'Felder behalten ihr letztes Ergebnis, weil der neue Inhalt nicht an ihre Stelle passt:',
		objects: 'Bilder und andere Objekte des eingefügten Textes werden nicht angezeigt.',
		notes: 'Fuß- und Endnoten sowie Kommentare des eingefügten Textes werden nicht angezeigt.',
		lists:
			'Automatische Listennummern und Aufzählungszeichen des eingefügten Textes werden nicht angezeigt.',
		styles: 'Der eingefügte Text verwendet Formatvorlagen, die dieses Dokument nicht enthält.',
		links: 'Einige Links des eingefügten Textes wurden weggelassen.',
		sections:
			'Kopfzeilen, Fußzeilen und Abschnittseinstellungen der eingefügten Datei wurden weggelassen.',
	},
	es: {
		unread:
			'Los campos conservan su último resultado porque estos archivos no estaban disponibles o no se pudieron leer:',
		limit:
			'Los campos conservan su último resultado porque esta actualización alcanzó su límite de archivos incluidos en:',
		place:
			'Los campos conservan su último resultado porque el contenido nuevo no cabe en su lugar:',
		objects: 'No se muestran las imágenes ni otros objetos del texto incluido.',
		notes: 'No se muestran las notas ni los comentarios del texto incluido.',
		lists: 'No se muestran los números ni las viñetas automáticos del texto incluido.',
		styles: 'El texto incluido usa estilos que este documento no tiene.',
		links: 'Se han omitido algunos vínculos del texto incluido.',
		sections:
			'Se han omitido los encabezados, los pies de página y la configuración de secciones del archivo incluido.',
	},
	fr: {
		unread:
			'Les champs conservent leur dernier résultat, car ces fichiers étaient indisponibles ou illisibles :',
		limit:
			'Les champs conservent leur dernier résultat, car cette mise à jour a atteint sa limite de fichiers inclus à :',
		place:
			'Les champs conservent leur dernier résultat, car le nouveau contenu ne convient pas à leur emplacement :',
		objects: 'Les images et autres objets du texte inclus ne sont pas affichés.',
		notes: 'Les notes et commentaires du texte inclus ne sont pas affichés.',
		lists: 'Les numéros et puces automatiques du texte inclus ne sont pas affichés.',
		styles: 'Le texte inclus utilise des styles absents de ce document.',
		links: 'Certains liens du texte inclus ont été omis.',
		sections:
			'Les en-têtes, pieds de page et paramètres de section du fichier inclus ont été omis.',
	},
	'zh-CN': {
		unread: '以下文件不可用或无法读取，因此域保留上次的结果：',
		limit: '此次更新已达到所包含文件的限制，因此以下文件的域保留上次的结果：',
		place: '新内容无法放入域所在的位置，因此以下文件的域保留上次的结果：',
		objects: '未显示所包含文本中的图片和其他对象。',
		notes: '未显示所包含文本中的脚注、尾注和批注。',
		lists: '未显示所包含文本中的自动编号和项目符号。',
		styles: '所包含的文本使用了此文档没有的样式。',
		links: '已省略所包含文本中的部分链接。',
		sections: '已省略所包含文件的页眉、页脚和节设置。',
	},
	ja: {
		unread: '次のファイルが利用できないか読み取れないため、フィールドは前回の結果を保持します:',
		limit:
			'この更新で挿入ファイルの上限に達したため、次のファイルのフィールドは前回の結果を保持します:',
		place:
			'新しい内容が元の位置に収まらないため、次のファイルのフィールドは前回の結果を保持します:',
		objects: '挿入されたテキストの図やその他のオブジェクトは表示されません。',
		notes: '挿入されたテキストの脚注、文末脚注、コメントは表示されません。',
		lists: '挿入されたテキストの自動の段落番号と行頭文字は表示されません。',
		styles: '挿入されたテキストは、この文書にないスタイルを使用しています。',
		links: '挿入されたテキストの一部のリンクは省略されています。',
		sections: '挿入されたファイルのヘッダー、フッター、セクション設定は省略されています。',
	},
	ko: {
		unread: '다음 파일을 사용할 수 없거나 읽을 수 없으므로 필드는 마지막 결과를 유지합니다:',
		limit:
			'이번 업데이트가 포함 파일 제한에 도달했으므로 다음 파일의 필드는 마지막 결과를 유지합니다:',
		place: '새 콘텐츠가 해당 위치에 맞지 않으므로 다음 파일의 필드는 마지막 결과를 유지합니다:',
		objects: '포함된 텍스트의 그림 및 기타 개체는 표시되지 않습니다.',
		notes: '포함된 텍스트의 각주, 미주, 메모는 표시되지 않습니다.',
		lists: '포함된 텍스트의 자동 번호 매기기와 글머리 기호는 표시되지 않습니다.',
		styles: '포함된 텍스트에서 이 문서에 없는 스타일을 사용합니다.',
		links: '포함된 텍스트의 일부 링크는 생략됩니다.',
		sections: '포함된 파일의 머리글, 바닥글, 구역 설정은 생략됩니다.',
	},
};

/** What the update needs from the editor besides its text. */
export interface IncludedFilesHost {
	contentWidth(): number;
	newMediaPartName(contentType: string): string;
	stage(partName: string, part: PendingMediaPart): void;
}

type Picture = Awaited<ReturnType<typeof readReplacement>>;
/** What one file holds. */
type Opened = { kind: 'text'; document: IncludedDocument } | { kind: 'picture'; picture: Picture };
type Result =
	| { kind: 'text'; blocks: DocumentModel['blocks'] }
	| { kind: 'picture'; picture: Picture };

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

/** A document read once for all the fields that name it. */
class IncludedDocument {
	/** The content before each top-level block and after the last, as `contentSize` counts. */
	private readonly sizes: number[] = [0];
	private indexed: ReturnType<IncludedDocument['index']> | undefined;
	private readonly contents = new Map<string, DocumentModel>();

	constructor(
		private readonly model: DocumentModel,
		contentSize: (blocks: DocumentModel['blocks']) => number,
	) {
		for (const block of model.blocks) this.sizes.push(this.sizes.at(-1)! + contentSize([block]));
	}

	/** What finding a bookmark needs, made with the first field that names one. */
	private index() {
		const doc = modelToDoc(this.model);
		/** Where each top-level block starts. */
		const starts: number[] = [];
		doc.forEach((_node, offset) => void starts.push(offset));
		const ranges = new Map<string, { from: number; to: number }>();
		for (const { name, from, to } of bookmarkRanges(doc))
			if (!ranges.has(name.toLowerCase())) ranges.set(name.toLowerCase(), { from, to });
		return { doc, starts, ranges };
	}

	/** The content of bookmark `name`, or the whole body; `spend` pays for it before it is made. */
	content(name: string | undefined, spend: (size: number) => void): DocumentModel {
		if (!name) {
			spend(this.sizes.at(-1)!);
			return this.model;
		}
		const key = name.toLowerCase();
		const { doc, starts, ranges } = (this.indexed ??= this.index());
		const range = ranges.get(key);
		if (!range) throw new Error('No such bookmark.');
		const first = blockAt(starts, range.from);
		const last = blockAt(starts, range.to);
		spend(this.sizes[last + 1]! - this.sizes[first]!);
		let content = this.contents.get(key);
		if (!content) {
			content = this.cut(doc.slice(range.from, range.to).content, first, last);
			this.contents.set(key, content);
		}
		return content;
	}

	/** `content` of the blocks `first` to `last` as a document. */
	private cut(content: Fragment, first: number, last: number): DocumentModel {
		const { model } = this;
		const blocks = content.firstChild?.isInline
			? schema.nodes.paragraph!.create(null, content)
			: content;
		// Only the blocks the bookmark touches, so that a cut costs what it holds.
		const prior = { ...model, blocks: model.blocks.slice(first, last + 1) };
		const ids = new Set(prior.blocks.map(({ id }) => id));
		const ended = model.sections?.slice(0, -1).filter((section) => ids.has(section.endsAtBlockId));
		const cut = docToModel(schema.node('doc', null, blocks), prior).blocks;
		// The last section of a file is no section break; its headers belong to the whole file.
		const { headers: _headers, footers: _footers, ...rest } = model.sections?.at(-1) ?? {};
		const sections = ended?.length
			? [...ended, rest as NonNullable<DocumentModel['sections']>[number]]
			: [];
		return { ...model, blocks: cut, sections };
	}
}

/** The index of the top-level block, of those starting at `starts`, that holds a position. */
function blockAt(starts: readonly number[], pos: number): number {
	let [low, high] = [0, starts.length - 1];
	while (low < high) {
		const middle = Math.ceil((low + high) / 2);
		if (starts[middle]! <= pos) low = middle;
		else high = middle - 1;
	}
	return low;
}

let serial = 0;

/**
 * Asks `source` for the files of the fields to update; undefined when there are none. A document
 * is opened under `limits`, as the element opens one.
 */
export async function loadIncludedFiles(
	doc: ProseMirrorNode,
	selected: readonly EditorField[] | undefined,
	source: WordFieldFileSource,
	target: DocumentModel,
	locale: EditorLocale,
	limits?: DocxLoadLimits,
	maxRuns = MAX_TOTAL_RUNS,
): Promise<IncludedFiles | undefined> {
	const { includeField, includedBlocks, contentSize } = await loadIncludeFields();
	const fields = includeFields(doc, selected, includeField);
	if (!fields.length) return undefined;
	const kept: Record<Kept, Set<string>> = {
		unread: new Set(),
		limit: new Set(),
		place: new Set(),
	};
	const lost = new Set<IncludeLoss>();
	const loaded: Loaded[] = [];
	let bytesLeft = MAX_TOTAL_BYTES;
	let runsLeft = maxRuns;
	let spent = false;
	const spend = (size: number) => {
		spent ||= size > runsLeft;
		if (size > runsLeft) throw new LimitError();
		runsLeft -= size;
	};
	const read = async ({ kind, file }: IncludeField): Promise<Opened> => {
		const bytes = await source({ field: kind === 'text' ? 'INCLUDETEXT' : 'INCLUDEPICTURE', file });
		if (!(bytes instanceof Uint8Array) || !bytes.length) throw new Error('No file.');
		if (bytes.length > bytesLeft) throw new LimitError();
		bytesLeft -= bytes.length;
		if (kind === 'picture')
			return { kind, picture: await readReplacement(new Blob([bytes.slice()]), locale) };
		const { loadDocument } = await import('ooxml-core/docx/load');
		const { model } = await loadDocument(bytes.slice(), limits && { limits });
		spend(contentSize(model.blocks));
		return { kind, document: new IncludedDocument(model, contentSize) };
	};
	/** Each file, read once; a file that failed fails again without a second try. */
	const files = new Map<string, Promise<Opened>>();
	const open = (include: IncludeField): Promise<Opened> => {
		const key = `${include.kind}:${include.file}`;
		let opened = files.get(key);
		if (!opened) {
			// Reading a file costs more than its size tells, so none is opened past the budget.
			if (spent || files.size >= MAX_FILES) throw new LimitError();
			files.set(key, (opened = read(include)));
		}
		return opened;
	};
	for (const { field, include } of fields) {
		try {
			const opened = await open(include);
			if (opened.kind === 'picture') loaded.push({ field, include, result: opened });
			else {
				const content = opened.document.content(include.bookmark, spend);
				const prefix = `inc${Date.now().toString(36)}-${serial++}-`;
				const copy = includedBlocks(content, target, prefix);
				copy.lost.forEach((loss) => lost.add(loss));
				loaded.push({ field, include, result: { kind: 'text', blocks: copy.blocks } });
			}
		} catch (error) {
			// One damaged or refused file leaves its fields alone and does not stop the others.
			const limit = error instanceof LimitError || error instanceof RangeError;
			kept[limit ? 'limit' : 'unread'].add(include.file);
		}
	}
	return {
		apply(tr, model, host) {
			const nodes = contentNodes(loaded, model);
			const parts = new Map<Picture, string>();
			// Later fields first, so an edit never moves one still to be done.
			for (const item of loaded.sort((a, b) => b.field.from - a.field.from))
				if (
					!(item.result.kind === 'text'
						? putText(tr, item.field, nodes.get(item) ?? [], model)
						: putPicture(tr, item, item.result.picture, host, parts))
				)
					kept.place.add(item.include.file);
		},
		message() {
			const texts = MESSAGES[locale];
			const parts = (['unread', 'limit', 'place'] as const).flatMap((reason) => {
				const names = [...kept[reason]];
				if (!names.length) return [];
				const shown = names.slice(0, 5).map((name) => shorten(name));
				return [`${texts[reason]} ${shown.join(', ')}${names.length > 5 ? ', …' : ''}`];
			});
			for (const loss of lost) parts.push(texts[loss]);
			return parts.length ? parts.join(' ') : undefined;
		},
	};
}

const shorten = (name: string) => (name.length > 80 ? `${name.slice(0, 80)}…` : name);

/** The editor's nodes for the blocks of each text result, made together. */
function contentNodes(loaded: readonly Loaded[], model: DocumentModel) {
	const nodes = new Map<Loaded, ProseMirrorNode[]>();
	const owners: Loaded[] = [];
	const blocks: DocumentModel['blocks'] = [];
	for (const item of loaded) {
		if (item.result.kind !== 'text') continue;
		nodes.set(item, []);
		for (const block of item.result.blocks) {
			blocks.push(block);
			owners.push(item);
		}
	}
	if (blocks.length)
		modelToDoc({ ...model, blocks }).forEach((node, _offset, index) => {
			nodes.get(owners[index]!)?.push(node);
		});
	return nodes;
}

/**
 * `nodes` as the result of `field`; false when the field's place cannot hold them. Each paragraph
 * mark carries its paragraph's properties: those of the content come with it, and the host's own
 * mark, after the field, still ends the last paragraph with its identity, style and section.
 */
function putText(
	tr: Transaction,
	field: EditorField,
	nodes: ProseMirrorNode[],
	model: DocumentModel,
): boolean {
	const { from, to } = field.result!;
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
	const $to = tr.doc.resolve(to);
	const container = $from.node(-1);
	if (container !== $to.node(-1) || holdsSectionEnd(tr.doc, from, to, $to.parent, model))
		return false;
	// The markers' paragraphs take the first and the last paragraph of the content.
	if (!nodes[0]!.isTextblock)
		nodes.unshift(startParagraph($from.parent, $from.parent === $to.parent));
	if (!nodes.at(-1)!.isTextblock) nodes.push(schema.nodes.paragraph!.create());
	const at = $from.index(-1);
	if (nodes.some((node) => !container.canReplaceWith(at, at, node.type))) return false;
	// A block control around the start of the field stays around everything it shows.
	const { contentControl, outerContentControls } = $from.parent.attrs;
	const placed = nodes.map((node, index) => {
		if (index === nodes.length - 1)
			return $to.parent.type.create($to.parent.attrs, node.content, node.marks);
		const attrs = { ...node.attrs, contentControl, outerContentControls };
		return contentControl ? node.type.create(attrs, node.content, node.marks) : node;
	});
	const first = placed[0]!;
	markGenerated(tr, placed.slice(0, -1)).replace(
		from,
		to,
		new Slice(Fragment.fromArray(placed), 1, 1),
	);
	// Replacing joins the first paragraph to the marker's, which keeps its own attributes.
	if (placed.length > 1 || $from.parent !== $to.parent)
		tr.setNodeMarkup($from.before(), first.type, first.attrs, first.marks);
	return true;
}

/**
 * The paragraph of the text before a field whose content starts with a table: the host's own
 * (`parent`). When the field also ends in it, that end keeps the identity and what is there once.
 */
function startParagraph(parent: ProseMirrorNode, ends: boolean): ProseMirrorNode {
	if (!ends) return parent.type.create(parent.attrs);
	return parent.type.create({
		...parent.attrs,
		id: `inc${Date.now().toString(36)}-edge${serial++}`,
		bookmarks: [],
		bookmarkAnchors: null,
		permissions: null,
		markRevision: null,
		markInsertion: null,
	});
}

/** Whether a section ends in a block of `from`..`to` other than the one the field ends in. */
function holdsSectionEnd(
	doc: ProseMirrorNode,
	from: number,
	to: number,
	last: ProseMirrorNode,
	model: DocumentModel,
): boolean {
	const ends = new Set(model.sections?.slice(0, -1).map((section) => section.endsAtBlockId));
	let found = false;
	if (ends.size)
		doc.nodesBetween(from, to, (node) => {
			if (node !== last && ends.has(String(node.attrs.id ?? ''))) found = true;
			return !found && !node.isTextblock;
		});
	return found;
}

/** The new picture in place of the result's present one, else of the whole result. */
function putPicture(
	tr: Transaction,
	{ field, include }: Loaded,
	next: Picture,
	host: IncludedFilesHost,
	parts: Map<Picture, string>,
): boolean {
	// A simple field's result is text; Word saves a picture in a complex field.
	if (field.simple) return false;
	const { from, to } = field.result!;
	let old: { node: ProseMirrorNode; pos: number } | undefined;
	tr.doc.nodesBetween(from, to, (node, pos) => {
		if (!old && pos >= from && canReplaceImage(node)) old = { node, pos };
		return !old;
	});
	// Fields that name one file share its picture.
	const partName = parts.get(next) ?? host.newMediaPartName(next.part.contentType);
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
	if (!parts.has(next)) host.stage(partName, next.part);
	parts.set(next, partName);
	return true;
}
