// Paste Special gathers options; the requesting command applies them once.
import type { EmbeddedObjectPaste, PasteOptions } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { checkbox, radios, row } from './fields';
import { showDialog } from './frame';

const PASTE: ReadonlyArray<readonly [string, string]> = [
	['all', 'All'],
	['formulas', 'Formulas'],
	['values', 'Values'],
	['formats', 'Formats'],
	['noBorders', 'All except borders'],
	['mergeFormats', 'All merging conditional formats'],
	['widths', 'Column widths'],
	['comments', 'Comments'],
	['validation', 'Validation'],
];
const OPERATIONS: ReadonlyArray<readonly [string, string]> = [
	['none', 'None'],
	['add', 'Add'],
	['subtract', 'Subtract'],
	['multiply', 'Multiply'],
	['divide', 'Divide'],
];

export interface PasteSpecialProps {
	/** Embedded objects are on the clipboard, and whether their previews can be pasted as pictures. */
	objects?: { picture: boolean };
}

/** The choices for cells mean nothing for an object, so it has a list of its own. */
function openPasteObject(ctx: EditorContext, picture: boolean) {
	const as = radios(
		ctx,
		'Paste',
		[['object', 'Embedded Object'], ...(picture ? [['picture', 'Picture'] as const] : [])],
		'object',
	);
	return showDialog<EmbeddedObjectPaste>(ctx, {
		name: 'paste-special',
		heading: 'Paste Special',
		body: [as.element],
		opened: () => as.inputs[0]?.focus(),
		submit: () => as.get() as EmbeddedObjectPaste,
	});
}

export function openPasteSpecial(
	ctx: EditorContext,
	{ objects }: PasteSpecialProps = {},
): Promise<PasteOptions | EmbeddedObjectPaste | undefined> {
	if (objects) return openPasteObject(ctx, objects.picture);
	const paste = radios(ctx, 'Paste', PASTE, 'all');
	const operation = radios(ctx, 'Operation', OPERATIONS, 'none');
	const skip = checkbox(ctx, 'Skip blanks');
	const transpose = checkbox(ctx, 'Transpose');
	return showDialog<PasteOptions>(ctx, {
		name: 'paste-special',
		heading: 'Paste Special',
		body: [row(ctx, paste.element, operation.element), row(ctx, skip.wrapper, transpose.wrapper)],
		opened: () => paste.inputs[0]?.focus(),
		submit: () => {
			return {
				mode: paste.get() as NonNullable<PasteOptions['mode']>,
				transpose: transpose.input.checked,
				skipBlanks: skip.input.checked,
				operation: operation.get() as NonNullable<PasteOptions['operation']>,
			};
		},
	});
}
