/**
 * The fonts a Word document embeds (`w:embedRegular` and its siblings, `word/fonts/*.odttf`),
 * registered as browser `FontFace`s for as long as that document is open, so the editor measures
 * and draws with them as Word does on a machine without the family. The bytes come from the
 * package itself (de-obfuscated by `ooxml-core`), so nothing is requested from the network, and
 * the faces live in memory only: they are removed when the document is replaced or the editor
 * goes away, and are never written to storage.
 *
 * @module docx/embedded-fonts
 */
import { embeddedFontFiles, type DocumentModel, type EmbeddedFontFile } from 'ooxml-core/docx';
import { createHostFonts, type HostFonts } from '../fonts/host-fonts';

/** The part of a browser `FontFaceSet` the registration uses; injectable for tests. */
export interface EmbeddedFontSet {
	add(face: FontFace): unknown;
	delete(face: FontFace): unknown;
}

/**
 * One editor's embedded faces, registered through the same code as the host's `fonts` option
 * (`fonts/host-fonts.ts`). The load path lays the new document out itself, so the change is not
 * announced to the font set's listeners (which would lay the outgoing document out again).
 */
export class DocxEmbeddedFonts {
	#set: EmbeddedFontSet | undefined;
	#fonts: HostFonts | undefined;
	#generation = 0;
	/** The families the open document embeds, so no webfont is requested for them. */
	families: readonly string[] = [];

	/**
	 * Replaces the faces of the previous document with those of `model`. Never rejects: a face
	 * the browser cannot parse is skipped and its family falls back as before.
	 */
	async load(
		doc: Document | undefined,
		model: DocumentModel,
		target?: EmbeddedFontSet,
	): Promise<readonly string[]> {
		this.dispose();
		const generation = ++this.#generation;
		const set = target ?? (doc?.fonts as EmbeddedFontSet | undefined);
		if (!set || typeof FontFace === 'undefined' || !model.embeddedFonts?.length) return [];
		if (set !== this.#set) {
			this.#fonts?.dispose();
			this.#set = set;
			this.#fonts = createHostFonts(set as FontFaceSet, { announce: false });
		}
		let files: EmbeddedFontFile[] = [];
		try {
			files = await embeddedFontFiles(model);
		} catch {
			// A package that cannot be read again keeps the fallbacks.
		}
		if (generation !== this.#generation || !this.#fonts) return [];
		// A face the browser does not accept (or that forbids embedding) falls back.
		const { families } = await this.#fonts.set(files);
		if (generation !== this.#generation) return [];
		this.families = families;
		return this.families;
	}

	/** Removes this editor's embedded faces from the font set. Idempotent. */
	dispose(): void {
		this.#generation++;
		void this.#fonts?.set(null);
		this.families = [];
	}
}
