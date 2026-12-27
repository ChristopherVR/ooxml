// Insert > Object, and the editing of an embedded Office file. Loaded with the first object.
import {
	anchorToPixelBox,
	createGridMetrics,
	pictureAnchorAt,
	pixelBoxToAnchor,
	type EmbeddedDocumentObject,
	type Workbook,
} from 'ooxml-core/xlsx';
import { sheetLocked, target, type EditorContext } from 'ooxml-core/xlsx/ui';
import {
	fittedObjectSize,
	objectText,
	openOfficeObject,
	pickOfficeObject,
	type EditedObject,
} from '../../office-object/index';

const KINDS = ['xlsx', 'docx', 'pptx', 'vsdx'] as const;
/** A new object is no larger than this, about a screen of cells. */
const MAX_WIDTH_PX = 640;
const MAX_HEIGHT_PX = 640;

/** Insert > Object: Create New or Create from File. A new object is opened for editing at once. */
export async function insertOfficeObject(ctx: EditorContext): Promise<void> {
	const current = target(ctx);
	if (!current) return;
	const live = () => {
		const active = target(ctx);
		return (
			!ctx.readOnly() &&
			active?.session === current.session &&
			active.ws === current.ws &&
			!sheetLocked(ctx, 'objects')
		);
	};
	const picked = await pickOfficeObject(ctx.root, {
		locale: ctx.locale(),
		heading: ctx.t('Insert Object'),
	});
	if (!picked || !live()) return;
	const { preview } = picked;
	const { width, height } = fittedObjectSize(preview, MAX_WIDTH_PX, MAX_HEIGHT_PX);
	const drawing = current.session.insertLocalObject(current.sheet, {
		kind: 'object',
		name: picked.name,
		format: picked.format,
		bytes: picked.bytes,
		preview: preview.png,
		showContent: preview.showContent,
		anchor: pictureAnchorAt(current.active, width, height),
	});
	ctx.selection.set({ drawing });
	const shared = tellShared(ctx);
	const object = current.ws.drawings[drawing];
	if (picked.created && object?.kind === 'embeddedObject')
		await openEmbeddedObject(ctx, object, shared);
}

/** A room does not carry embedded files: whether the person was told so. */
function tellShared(ctx: EditorContext): boolean {
	if (!ctx.isCollaborating?.()) return false;
	ctx.toast(
		objectText(ctx.locale())('This object is only on this device. Collaborators do not see it.'),
		'warning',
	);
	return true;
}

/** Where `object` is now; a copy of it that shares its package is not mistaken for it. */
function placeOf(workbook: Workbook, object: EmbeddedDocumentObject) {
	const places = workbook.sheets.flatMap((sheet, s) =>
		sheet.drawings.flatMap((drawing, index) =>
			drawing.kind === 'embeddedObject' && drawing.partName === object.partName
				? [{ sheet, s, index, drawing }]
				: [],
		),
	);
	return (
		places.find(({ drawing }) => drawing === object) ??
		(places.length === 1 ? places[0] : undefined)
	);
}

/** Edit Object: opens the embedded file in the host's editor for it, or as a copy. */
export async function openEmbeddedObject(
	ctx: EditorContext,
	object: EmbeddedDocumentObject,
	told = false,
): Promise<void> {
	const session = ctx.session();
	if (!session) return;
	const kind = KINDS.find((each) => object.partName.toLowerCase().endsWith(`.${each}`));
	const bytes = session.workbook.source?.parts.get(object.partName);
	let shown = object;
	const apply = ({ bytes: file, preview, scaleX, scaleY }: EditedObject) => {
		const place = ctx.session() === session && !ctx.readOnly() && placeOf(session.workbook, shown);
		if (!place) return false;
		const { sheet, s, index, drawing } = place;
		if (sheet.protection?.sheet && !sheet.protection.allow?.includes('objects')) return false;
		const metrics = createGridMetrics(sheet, { zoom: 100 });
		const box = anchorToPixelBox(sheet, drawing.anchor, metrics);
		const resized = { ...box, w: Math.max(1, box.w * scaleX), h: Math.max(1, box.h * scaleY) };
		session.replaceEmbeddedObject(s, index, {
			bytes: file,
			preview,
			...(scaleX === 1 && scaleY === 1
				? {}
				: { anchor: pixelBoxToAnchor(sheet, resized, metrics, drawing.anchor) }),
		});
		const next = session.workbook.sheets[s]?.drawings[index];
		if (next?.kind === 'embeddedObject') shown = next;
		told ||= tellShared(ctx);
		return true;
	};
	await openOfficeObject(ctx.host, {
		path: object.partName,
		name: object.name || ctx.t('Embedded Object'),
		// A kind that no editor here reads is refused by the reader of the package.
		kind: kind ?? 'xlsx',
		bytes: bytes ?? new Uint8Array(),
		asIcon: !object.showContent,
		locale: ctx.locale(),
		...(ctx.readOnly() || sheetLocked(ctx, 'objects') ? {} : { apply }),
	});
}
