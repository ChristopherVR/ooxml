import { parseVsd } from '@christophervr/ole2/ole2-document';
import { fitsLegacyText, preserveLegacyStorages } from '../../vba/legacy-preservation';
import { openLegacyVsd, type ParseLegacyVsdOptions } from '../legacy';
import { VisioPackageError } from '../package-common';
import { decodeVisioPlainText } from '../plain-text';
import type { VisioGeometryEdit, VisioTextEdit } from '../edit-commands';

export type LegacyVsdEdit =
	| (VisioTextEdit & {
			/** The visible text from the preview, excluding its structural terminator. */
			original?: string;
	  })
	| Extract<VisioGeometryEdit, { type: 'move-shape' | 'rotate-shape' | 'flip-shape' }>;

function refuse(): never {
	throw new VisioPackageError(
		'UNSUPPORTED_VSD_EDIT',
		'The change cannot be preserved in the original Visio binary format.',
	);
}

type Drawing = ReturnType<typeof parseVsd>;

function applyEdit(document: Drawing, edit: LegacyVsdEdit): void {
	const pages = document.pages.filter((item) => String(item.id) === edit.pageId);
	if (pages.length !== 1) refuse();
	const shapes = pages[0]!.shapes.filter((item) => String(item.id) === edit.shapeId);
	if (shapes.length !== 1) refuse();
	const shape = shapes[0]!;
	if (edit.type === 'replace-plain-text') {
		const original = shape.text;
		if (original === undefined) refuse();
		const visible = decodeVisioPlainText(original);
		const replacement = original === visible ? edit.text : edit.text + '\n';
		if (
			(edit.original !== undefined && edit.original !== visible) ||
			!fitsLegacyText(original, replacement)
		)
			refuse();
		if (original !== replacement) shape.text = replacement;
		return;
	}
	const t = shape.transform ?? refuse();
	if (edit.type === 'move-shape' && Number.isFinite(edit.x) && Number.isFinite(edit.y))
		shape.transform = { ...t, pinX: edit.x, pinY: edit.y };
	else if (edit.type === 'rotate-shape' && Number.isFinite(edit.angle))
		shape.transform = { ...t, angle: edit.angle };
	else if (edit.type === 'flip-shape' && edit.axis === 'horizontal')
		shape.transform = { ...t, flipX: !t.flipX };
	else if (edit.type === 'flip-shape' && edit.axis === 'vertical')
		shape.transform = { ...t, flipY: !t.flipY };
	else refuse();
}

/** Stage supported v11 changes on one detached document, under one deadline.
 * The binary codec owns exact block fit and dependency checks. Pins are parent-local
 * drawing inches and rotation is in radians. Failed batches yield no partial copy. */
export function editLegacyVsdCopy(
	bytes: Uint8Array,
	edits: readonly LegacyVsdEdit[] | LegacyVsdEdit,
	options: ParseLegacyVsdOptions,
): Uint8Array {
	const { check } = openLegacyVsd(bytes, options);
	try {
		const document = parseVsd(bytes);
		for (const edit of 'type' in edits ? [edits] : edits) {
			check();
			applyEdit(document, edit);
		}
		check();
		const output = document.serialize();
		check();
		preserveLegacyStorages(bytes, output, ['visiodocument']);
		check();
		return output;
	} catch (error) {
		if (error instanceof VisioPackageError) throw error;
		return refuse();
	}
}
