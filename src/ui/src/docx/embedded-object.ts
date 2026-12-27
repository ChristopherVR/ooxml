// Insert > Object, and the editing of an embedded Office file. Loaded with the first object.
import type { InlineImage } from 'ooxml-core/docx';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { closeHistory } from 'prosemirror-history';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import {
	fittedObjectSize,
	openOfficeObject,
	pickOfficeObject,
	type EditedObject,
} from '../office-object/index';
import { focusView } from './focus-view';
import type { InsertControllerHost } from './insert-controller';
import { translate, type EditorLocale } from './localization';
import { payloadBytes } from './object-copy';
import { insertPicture, newPicturePartName } from './picture-commands';
import { editableTargets, locatePicture, showRefusal, sourceAttrs } from './picture-image-edit';

type OfficePackage = Extract<NonNullable<InlineImage['payload']>, { kind: 'officePackage' }>;
type Pending = InsertControllerHost['stageMedia'];

export interface ObjectHost extends InsertControllerHost {
	/** False once another document is open, which may name its files as this one did. */
	isOpen?(): boolean;
}

const PREVIEW = 'image/png';

/** The Office file `node` shows a picture of. */
export function officePackageOf(node: ProseMirrorNode | null): OfficePackage | undefined {
	const { payload } = node?.attrs ?? {};
	if (typeof payload !== 'string' || !payload.includes('"officePackage"')) return undefined;
	return JSON.parse(payload) as OfficePackage;
}

/** New part names for a package and its picture, both unused in the document and its room. */
function newParts(host: InsertControllerHost, extension: string) {
	const preview = (host.newMediaPartName ?? newPicturePartName)(PREVIEW);
	const stem = preview.slice(preview.lastIndexOf('/') + 1, preview.lastIndexOf('.'));
	return { preview, file: `word/embeddings/${stem}.${extension}` };
}

/** Insert > Object: Create New or Create from File. A new object is opened for editing at once. */
export async function insertOfficeObject(
	view: EditorView,
	locale: EditorLocale,
	host: ObjectHost,
	stage: NonNullable<Pending>,
): Promise<void> {
	const parent = host.toolbar();
	// A co-author may edit while the dialog is open: the caret stays where it is in the text.
	const current = () => host.view() === view && view.editable;
	if (!parent?.isConnected || !current()) return;
	let at: number | undefined;
	try {
		const picked = await pickOfficeObject(parent, { locale, heading: translate(locale, 'Object') });
		if (!picked || !current()) return;
		const { format, preview } = picked;
		const parts = newParts(host, format.extension);
		stage(parts.file, { bytes: picked.bytes, contentType: format.mime });
		stage(parts.preview, { bytes: preview.png, contentType: PREVIEW });
		const { page } = host.model();
		const size = fittedObjectSize(
			preview,
			Math.max(16, host.contentWidth()),
			Math.max(16, page.height - page.marginTop - page.marginBottom),
		);
		insertPicture(view, {
			partName: parts.preview,
			relId: '',
			contentType: PREVIEW,
			payload: {
				kind: 'officePackage',
				partName: parts.file,
				progId: format.progId,
				...(preview.showContent ? { showContent: true } : {}),
			},
			widthPx: size.width,
			heightPx: size.height,
			altText: picked.name,
			title: picked.name,
		});
		focusView(view);
		view.state.doc.descendants((node, pos) => {
			if (node.attrs.partName === parts.preview) at = pos;
			return at === undefined;
		});
		if (!picked.created) return;
	} catch {
		host.reportError(new Error(translate(locale, 'Could not insert the selected file.')));
		return;
	}
	// The caret stays after the object, so that the next insertion does not replace it.
	if (at !== undefined) await openEmbeddedObject(view, at, locale, host, stage);
}

/** The commands of the ribbon and the menu; `open` for what is selected once this code has loaded. */
export async function runObjectCommand(
	command: 'insert' | 'open',
	view: EditorView | undefined,
	locale: EditorLocale,
	host: ObjectHost,
	stage: NonNullable<Pending>,
): Promise<void> {
	if (!view || view.isDestroyed) return;
	const { selection } = view.state;
	if (command === 'insert') await insertOfficeObject(view, locale, host, stage);
	else if (selection instanceof NodeSelection)
		await openEmbeddedObject(view, selection.from, locale, host, stage);
}

/** Edit Object: opens the Office file at `pos` in the host's editor for it, or as a copy. */
export async function openEmbeddedObject(
	view: EditorView,
	pos: number,
	locale: EditorLocale,
	host: ObjectHost,
	stage: NonNullable<Pending>,
): Promise<void> {
	let node = view.state.doc.nodeAt(pos);
	let file = officePackageOf(node);
	const parent = host.toolbar();
	if (!node || !file || !parent) return;
	let target = { node, pos };
	let { doc } = view.state;
	const editable = view.editable && editableTargets(view.state, [target]).length > 0;
	const { OFFICE_OBJECT_KINDS, officeObjectFormat } = await import('ooxml-core/office-object');
	const { progId, partName, showContent } = file;
	const kind = OFFICE_OBJECT_KINDS.find((each) => partName.toLowerCase().endsWith(`.${each}`));
	const bytes = await payloadBytes(host, partName);
	/** The object where it is now: the document can change while the object is being edited. */
	const place = () => {
		if (view.isDestroyed || !view.editable || host.isOpen?.() === false) return undefined;
		const found: number[] = [];
		view.state.doc.descendants(({ attrs }, at) => {
			if (attrs.payload === target.node.attrs.payload) found.push(at);
		});
		// It may have moved or got another size. A copy of it shows the same file until one is edited.
		const at = locatePicture(target, doc, view.state.doc);
		return at !== undefined && found.includes(at) ? at : found.length === 1 ? found[0] : undefined;
	};
	const apply = async (edited: EditedObject) => {
		const at = place();
		if (at === undefined || !kind) return false;
		node = view.state.doc.nodeAt(at)!;
		if (!editableTargets(view.state, [{ node, pos: at }]).length) {
			await showRefusal(view, host.model().protection, locale);
			return false;
		}
		file = officePackageOf(node)!;
		const parts = newParts(host, kind);
		stage(parts.file, {
			bytes: edited.bytes,
			contentType: officeObjectFormat(kind).mime,
		});
		stage(parts.preview, { bytes: edited.preview, contentType: PREVIEW });
		const history = wordYjsPluginKey.getState(view.state);
		history?.stopCapturing();
		const { widthPx, heightPx } = node.attrs;
		const { selection } = view.state;
		const selected = selection instanceof NodeSelection && selection.from === at;
		view.dispatch(
			closeHistory(
				view.state.tr.setNodeMarkup(at, undefined, {
					...node.attrs,
					...sourceAttrs(node),
					partName: parts.preview,
					contentType: PREVIEW,
					payload: JSON.stringify({ ...file, partName: parts.file }),
					widthPx: Math.max(1, Math.round(Number(widthPx) * edited.scaleX)),
					heightPx: Math.max(1, Math.round(Number(heightPx) * edited.scaleY)),
				}),
			),
		);
		history?.stopCapturing();
		// With track changes on, the old object stays as a deletion beside the new one.
		let shown: number | undefined;
		view.state.doc.descendants((child, childPos) => {
			if (child.attrs.partName === parts.preview) shown = childPos;
			return shown === undefined;
		});
		if (shown === undefined) return false;
		if (selected)
			view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, shown)));
		({ doc } = view.state);
		target = { node: doc.nodeAt(shown)!, pos: shown };
		host.refresh?.();
		return true;
	};
	await openOfficeObject(parent, {
		path: partName,
		name: String(node.attrs.altText || node.attrs.title || progId),
		// A kind that no editor here reads is refused by the reader of the package.
		kind: kind ?? 'docx',
		bytes: bytes ?? new Uint8Array(),
		asIcon: !showContent,
		locale,
		...(editable ? { apply } : {}),
	});
}
