/**
 * Stores the saved bytes of an embedded document in the file that contains it, with a new picture
 * of its content, as one step of that file's undo history. It rejects when the object is no longer
 * there, or when the bytes are not a file of the same kind.
 */
export type EmbeddedDocumentUpdate = (bytes: Uint8Array) => Promise<void>;

/**
 * The detail of the cancelable `file-command` event an editor raises to open a file embedded in
 * its document. A host with an editor for it calls `preventDefault()` and opens `bytes` there.
 */
export interface OpenEmbeddedDocumentDetail {
	command: 'openEmbeddedDocument';
	/** The part of the containing file that holds it, such as `word/embeddings/object1.xlsx`. */
	path: string;
	fileName: string;
	bytes: Uint8Array;
	/**
	 * Call it with the file each time its editor saves, until that editor closes. Absent when the
	 * containing document cannot be changed: what is opened is then a copy.
	 */
	update?: EmbeddedDocumentUpdate;
}
