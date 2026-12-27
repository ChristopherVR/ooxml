import {
	FILE_COMMAND_EVENT,
	type EmbeddedDocumentUpdate,
	type OpenEmbeddedDocumentDetail,
} from 'ooxml-core/embedding';
import type { OfficeObjectKind } from 'ooxml-core/office-object';
import { readEmbeddableOfficePackage } from 'ooxml-core/opc';
import { alertDialog, confirmDialog } from '../dialog/message-dialogs';
import { displayLanguageFor } from '../language-scope';
import { editedObject, type EditedObject } from './object-preview';
import { objectText } from './strings';

export interface OpenOfficeObject {
	/** The part of the containing file that holds the object, or another name for it there. */
	path: string;
	name: string;
	kind: OfficeObjectKind;
	bytes: Uint8Array;
	asIcon: boolean;
	locale?: string | undefined;
	/**
	 * Stores the edited object as one undo step; false when it is no longer there. Left out where
	 * the document cannot be edited: the object then opens as a copy.
	 */
	apply?: (edited: EditedObject) => boolean | Promise<boolean>;
	/** The editor's own command that changes the text of the object, named when no host takes it. */
	contentCommand?: string | undefined;
}

/** The name with the extension of its kind, for the editor's title and for a saved copy. */
function fileNameOf(name: string, kind: OfficeObjectKind): string {
	const clean = name.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').trim() || 'Object';
	return clean.toLowerCase().endsWith(`.${kind}`) ? clean : `${clean}.${kind}`;
}

function saveCopy(doc: Document, bytes: Uint8Array, name: string, type: string): void {
	const url = URL.createObjectURL(new Blob([bytes.slice()], { type }));
	const anchor = doc.createElement('a');
	anchor.href = url;
	anchor.download = name;
	anchor.hidden = true;
	doc.body.append(anchor);
	anchor.click();
	anchor.remove();
	setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Opens an embedded Office file for editing. A page has no other program to start, so the host is
 * asked: the cancelable `file-command` event `openEmbeddedDocument` carries the file, and `update`
 * to store what its editor saves. When no host takes it, the user is told so and offered a copy.
 */
export async function openOfficeObject(host: HTMLElement, object: OpenOfficeObject): Promise<void> {
	const { path, name, kind, asIcon, apply } = object;
	const doc = host.ownerDocument;
	const t = objectText(object.locale ?? displayLanguageFor(host, doc));
	const fileName = fileNameOf(name, kind);
	let current = object.bytes;
	let mime: string;
	try {
		({ mime } = await readEmbeddableOfficePackage(current, kind));
	} catch {
		await alertDialog({
			host,
			title: name,
			message: t(
				'The object could not be opened. Its file has macros, is damaged or too large, or has no editor here.',
			),
		});
		return;
	}
	const update: EmbeddedDocumentUpdate | undefined =
		apply &&
		(async (saved) => {
			await readEmbeddableOfficePackage(saved, kind).catch((cause: unknown) => {
				throw new RangeError(
					t(
						'The object could not be stored. Its file has macros, is over 32 MB or is no longer of the same file type. Save a copy to keep your edits.',
					),
					{ cause },
				);
			});
			const edited = await editedObject(current, saved, kind, name, asIcon);
			if (!(await apply(edited)))
				throw new Error(
					t('The object was deleted or changed meanwhile. Save a copy to keep your edits.'),
				);
			current = edited.bytes;
		});
	const detail: OpenEmbeddedDocumentDetail = {
		command: 'openEmbeddedDocument',
		path,
		fileName,
		bytes: current.slice(),
		...(update ? { update } : {}),
	};
	const unhandled = host.dispatchEvent(
		new CustomEvent(FILE_COMMAND_EVENT, {
			detail,
			bubbles: true,
			composed: true,
			cancelable: true,
		}),
	);
	if (!unhandled) return;
	const message = t(
		'This page cannot edit "{name}" ({type}). You can save a copy and open it in another app. The object in this file stays as it is.',
		{ name, type: t(kind) },
	);
	const command = object.contentCommand?.replace(/(?:\.{3}|…)$/u, '').trimEnd();
	const save = await confirmDialog({
		host,
		title: t('No editor for this object'),
		message: command
			? `${message} ${t('To change only its text, use "{command}" in the side pane.', { command })}`
			: message,
		confirmLabel: t('Save a Copy'),
		cancelLabel: t('Cancel'),
	});
	if (save) saveCopy(doc, object.bytes, fileName, mime);
}
