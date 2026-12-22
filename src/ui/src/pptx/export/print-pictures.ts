/**
 * Pictures that several slides of a print document show, such as the background of a master,
 * written once. The first slide with such a picture gives it an id; a later slide that places the
 * same picture the same way repeats it with a `<use>`. All pages are in one document, so the
 * reference resolves there.
 */

/** Shorter tags are not worth a reference. */
const MIN_CHARACTERS = 4096;

const IMAGE_RE = /<image\b(?:[^<>"]|"[^"<>]*")*\/>/gu;

export interface SharedPrintPictures {
	/**
	 * `svg` (markup the exporter wrote, not yet sanitized) with its known pictures as references.
	 * Call `keep` only when the page goes into the document, for later pages point at its pictures.
	 */
	share(svg: string): { svg: string; keep: () => void };
}

export function sharedPrintPictures(): SharedPrintPictures {
	/** Id by the whole tag, so a picture is shared only where its size and place agree too. */
	const known = new Map<string, string>();
	return {
		share(svg) {
			const added = new Map<string, string>();
			const shared = svg.replace(IMAGE_RE, (tag) => {
				if (tag.length < MIN_CHARACTERS) return tag;
				const id = known.get(tag) ?? added.get(tag);
				if (id) return `<use href="#${id}"/>`;
				if (/\sid\s*=/u.test(tag.replace(/"[^"]*"/gu, '""'))) return tag;
				const next = `print-picture-${known.size + added.size + 1}`;
				added.set(tag, next);
				return `<image id="${next}"${tag.slice('<image'.length)}`;
			});
			return {
				svg: shared,
				keep: () => {
					for (const [tag, id] of added) known.set(tag, id);
				},
			};
		},
	};
}
