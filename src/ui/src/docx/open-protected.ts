import type { DocxLoadLimits, LoadedDocument } from 'ooxml-core/docx';
import {
	ENCRYPTED_WARNING,
	encryptOoxmlPackage,
	isOoxmlCryptoError,
	loadDocument,
} from 'ooxml-core/docx/load';
import { promptDialog } from '../dialog/message-dialogs';
import { translate, type EditorLocale } from './localization';
import { loadEditorStrings } from './localization-strings';
import { protectCopies } from './protected-copies';

function encryptWith(password: string) {
	return (plain: Uint8Array) => encryptOoxmlPackage(plain, password);
}

export async function openProtected(
	host: HTMLElement,
	input: Uint8Array,
	limits: DocxLoadLimits | undefined,
	locale: EditorLocale,
	signal: AbortSignal,
): Promise<LoadedDocument> {
	await loadEditorStrings(locale);
	let retry = false;
	for (;;) {
		signal.throwIfAborted();
		const message = translate(
			locale,
			'Enter the password to open this document. Word will use it to protect saved copies while the document is open.',
		);
		const password = await promptDialog({
			host,
			signal,
			password: true,
			title: translate(locale, 'Open'),
			label: translate(locale, 'Password'),
			message: retry ? `${translate(locale, 'Incorrect password')}\n${message}` : message,
			confirmLabel: translate(locale, 'Open'),
			cancelLabel: translate(locale, 'Cancel'),
		});
		if (password === null) throw new DOMException('Open cancelled.', 'AbortError');
		try {
			const session = await loadDocument(input, { password, ...(limits && { limits }) });
			signal.throwIfAborted();
			if (!session.encryptedSource) throw new Error('The protected document changed during open.');
			protectCopies(session, encryptWith(password));
			session.model.warnings = session.model.warnings.filter((w) => w !== ENCRYPTED_WARNING);
			return session;
		} catch (error) {
			if (!isOoxmlCryptoError(error) || error.code !== 'incorrect-password') throw error;
			retry = true;
		}
	}
}
