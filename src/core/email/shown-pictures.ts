// Which attached files a body really shows. A file that is only named by the body (in a comment, by
// a hidden or damaged picture) must stay in the attachment list, or nobody would learn of it.

import type { EmailBlock } from './html-blocks';
import type { EmailAttachment } from './model';
import { encodeBase64Pieces } from './rtf-picture';

/** Drawn smaller than this (points), a picture that is larger itself is as good as hidden. */
const MIN_SHOWN = 3;

/** Whether a picture of `natural` pixels drawn at `width` by `height` points can be seen. */
export const isVisible = (
	width: number,
	height: number,
	natural: { width: number; height: number },
): boolean =>
	width >= Math.min(MIN_SHOWN, natural.width * 0.75) &&
	height >= Math.min(MIN_SHOWN, natural.height * 0.75);

/** Finds the attached file behind a picture's address. */
export class AttachedPictures {
	readonly #byId = new Map<string, EmailAttachment>();
	/** Files that an RTF body placed, whose pictures it holds as `data:` URLs, by their length. */
	readonly #placed = new Map<number, { file: EmailAttachment; base64?: string }[]>();
	constructor(attachments: readonly EmailAttachment[]) {
		for (const file of attachments) {
			if (file.contentId) this.#byId.set(file.contentId.toLowerCase(), file);
			if (!file.inline) continue;
			const length = Math.ceil(file.bytes.length / 3) * 4;
			const same = this.#placed.get(length);
			if (same) same.push({ file });
			else this.#placed.set(length, [{ file }]);
		}
	}
	/** The file a `cid:` address names. */
	byId(src: string): EmailAttachment | undefined {
		let id = src.slice(4);
		try {
			id = decodeURIComponent(id);
		} catch {
			// Keep the id as written.
		}
		return this.#byId.get(id.toLowerCase());
	}
	/** The files whose bytes a picture address stands for. */
	files(src: string): EmailAttachment[] {
		if (/^cid:/i.test(src)) {
			const file = this.byId(src);
			return file ? [file] : [];
		}
		const comma = src.indexOf(',') + 1;
		if (!comma || !/^data:/i.test(src)) return [];
		const data = src.slice(comma);
		return (this.#placed.get(data.length) ?? [])
			.filter((placed) => (placed.base64 ??= encodeBase64Pieces(placed.file.bytes)) === data)
			.map(({ file }) => file);
	}
}

/** The addresses of the pictures in `blocks` that take up room on the page. */
export function* pictureSources(blocks: readonly EmailBlock[]): Generator<string> {
	for (const { src } of shownPictures(blocks)) yield src;
}

/** Those pictures with the size in pixels that the message gives them. */
export function* shownPictures(
	blocks: readonly EmailBlock[],
): Generator<{ src: string; width?: number; height?: number }> {
	const drawn = (length: number | undefined) => length === undefined || length * 0.75 >= MIN_SHOWN;
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			for (const inline of block.inlines)
				if (inline.kind === 'image' && drawn(inline.width) && drawn(inline.height)) yield inline;
		} else if (block.kind === 'box') {
			if (block.style.backgroundImage) yield { src: block.style.backgroundImage.src };
			yield* shownPictures(block.blocks);
		} else if (block.kind === 'table') {
			if (block.style.backgroundImage) yield { src: block.style.backgroundImage.src };
			for (const row of block.rows)
				for (const cell of row.cells) {
					if (cell.style.backgroundImage) yield { src: cell.style.backgroundImage.src };
					yield* shownPictures(cell.blocks);
				}
		}
	}
}
