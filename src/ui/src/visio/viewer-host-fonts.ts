/**
 * The `fonts` option of one `<visio-viewer>`: the host's font files, registered in the viewer's
 * document while it is connected (`fonts/host-fonts`), awaited before a loaded drawing is first
 * shown, laid out again once a change has loaded, and handed to File > Export > PDF.
 *
 * @module visio/viewer-host-fonts
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';
import {
	createHostFonts,
	hostFontsSettled,
	mergePdfFonts,
	sameHostFonts,
	type HostFonts,
	type HostFontsOption,
} from '../fonts/host-fonts';

/**
 * How long a loaded drawing waits for the host's faces before it is shown anyway (a URL source
 * on a slow server must not hold the drawing back). Faces that load later redraw the page.
 */
export { HOST_FONTS_WAIT_MS } from '../fonts/host-fonts';

export class ViewerHostFonts {
	#option: HostFontsOption = null;
	#fonts: HostFonts;
	#connected = true;
	#disposed = false;
	/**
	 * `fontSet` is the viewer's own document's set; `relayout` measures and paints text again, and
	 * runs once every change of the registered faces has settled.
	 */
	constructor(
		fontSet: () => FontFaceSet | null | undefined,
		private readonly relayout: () => void,
	) {
		this.#fonts = createHostFonts(fontSet);
	}
	get option(): HostFontsOption {
		return this.#option;
	}
	/** Replace the host's fonts; the same files again (a re-render) change nothing. */
	set option(value: HostFontsOption) {
		const same = sameHostFonts(this.#option, value);
		this.#option = value ?? null;
		if (!same && this.#connected) void this.#apply();
	}
	/** Families registered and loaded. */
	get families(): readonly string[] {
		return this.#fonts.families;
	}
	/**
	 * What a loaded drawing waits for before its text is first laid out: the latest registration,
	 * bounded by `HOST_FONTS_WAIT_MS`; `undefined` when the host supplied no fonts.
	 */
	beforeShow(): Promise<unknown> | undefined {
		if (!this.#option?.length || !this.#connected || this.#disposed) return undefined;
		return hostFontsSettled(this.#fonts);
	}
	/** The PDF fonts: the host's byte (and local URL) entries first, then `extra` (`pdfFonts`). */
	async pdfFonts(extra: readonly PdfFontFile[]): Promise<PdfFontFile[]> {
		return mergePdfFonts(await this.#fonts.pdfFonts(), extra);
	}
	/** The viewer was connected (again): register the option's faces. */
	connect(): void {
		if (this.#connected || this.#disposed) return;
		this.#connected = true;
		if (this.#option?.length) void this.#apply();
	}
	/** The viewer left the page: its faces go with it until it is connected again. */
	disconnect(): void {
		if (!this.#connected || this.#disposed) return;
		this.#connected = false;
		void this.#fonts.set(null);
	}
	/** The viewer was destroyed: remove every face for good. */
	dispose(): void {
		this.#disposed = true;
		this.#connected = false;
		this.#fonts.dispose();
	}
	async #apply(): Promise<void> {
		const result = await this.#fonts.set(this.#option);
		// Only the latest registration reports a change, so a superseded one never repaints.
		if (result.changed && this.#connected && !this.#disposed) this.relayout();
	}
}
