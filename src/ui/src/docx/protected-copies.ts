import type { LoadedDocument } from 'ooxml-core/docx';

// Scope protection to the open document, outside its serializable model and
// undo/redo state. Copy the format from the finished package before wrapping it.
const protectors = new WeakMap<LoadedDocument, (plain: Uint8Array) => Promise<Uint8Array>>();
const formats = new WeakMap<Uint8Array, string>();

export function protectCopies(
	document: LoadedDocument,
	encrypt: (plain: Uint8Array) => Promise<Uint8Array>,
): void {
	protectors.set(document, encrypt);
}

/** An edited copy of a protected document is saved with the same password. */
export function keepProtection(from: LoadedDocument, to: LoadedDocument): void {
	const encrypt = protectors.get(from);
	if (!from.encryptedSource || !encrypt) return;
	to.encryptedSource = true;
	protectors.set(to, encrypt);
}

export function protectedExtension(bytes: Uint8Array): string | undefined {
	return formats.get(bytes);
}

export async function protectWordCopy(
	document: LoadedDocument,
	plain: Uint8Array,
): Promise<Uint8Array> {
	const encrypt = protectors.get(document);
	if (!encrypt)
		throw new Error('Reopen the protected document with its password before saving a copy.');
	const { officePackageExtension } = await import('ooxml-core/opc/vba');
	const extension = await officePackageExtension(plain);
	if (!extension || !/^do[ct][xm]$/u.test(extension))
		throw new Error('The protected copy has no recognized Word format.');
	const bytes = await encrypt(plain);
	formats.set(bytes, extension);
	return bytes;
}
