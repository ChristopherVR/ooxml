// Puts the text of a comment in the links its edit gave it. A link that stays the same is not
// touched, whatever else it has (a ScreenTip, a place in the document).
import type { StyleCatalogs } from './edit-styles';
import { isWordNavigableHref } from './hyperlink';
import { hyperlinkStyleId, isHyperlinkStyle } from './hyperlink-style';
import type { TextRun } from './model';
import type { Relationship } from './package-parts';
import { parseDirectRunProperties } from './run-properties';
import { setRunProperties } from './write-run';
import { first, makeW, named, REL_NS, WORD_NS, type XmlElement } from './xml';

/** The links of the comments part. */
export class CommentLinks {
	private readonly ids = new Map<string, string>();
	private readonly made = new Map<XmlElement, string>();
	/** The id of the Hyperlink style, once text of a new link has it. */
	usedStyle: string | undefined;

	constructor(
		readonly relationships: ReadonlyMap<string, Relationship>,
		private readonly add: (href: string) => string,
		private readonly catalogs: StyleCatalogs,
	) {}

	/** Gives `run` the Hyperlink style, unless it has another one, or takes it away. */
	private setStyle(run: XmlElement, linked: boolean): void {
		const now: TextRun = { text: '', ...parseDirectRunProperties(first(run, 'rPr')) };
		const { style, ...rest } = now;
		const id = linked && !style ? hyperlinkStyleId(this.catalogs) : undefined;
		if (id) this.usedStyle = id;
		else if (linked || !isHyperlinkStyle(style, this.catalogs.characterStyles)) return;
		setRunProperties(run.ownerDocument!, run, { ...rest, ...(id && { style: id }) }, now, false);
	}

	/** Takes `run` out of the link it is in, and into one to `href` when there is one. */
	relink(run: XmlElement, href: string | undefined): void {
		if (href !== undefined && !isWordNavigableHref(href)) return;
		const holder = run.parentNode as XmlElement;
		const linked = named(holder, 'hyperlink');
		// A tracked change, a field or a control around the text takes no link. Such a comment is read
		// only, which the record of a co-author need not say.
		if (!named((linked ? holder.parentNode : holder) as XmlElement, 'p')) return;
		if (linked) {
			const parent = holder.parentNode!;
			// What follows the run stays in the link it was in.
			const rest = holder.cloneNode(false) as XmlElement;
			while (run.nextSibling) rest.appendChild(run.nextSibling);
			parent.insertBefore(run, holder.nextSibling);
			if (rest.childNodes.length) parent.insertBefore(rest, run.nextSibling);
			if (!holder.childNodes.length) parent.removeChild(holder);
		}
		this.setStyle(run, href !== undefined);
		if (href === undefined) return;
		const previous = run.previousSibling as XmlElement | null;
		if (previous && this.made.get(previous) === href) {
			previous.appendChild(run);
			return;
		}
		const link = makeW(run.ownerDocument!, 'hyperlink');
		const id = this.ids.get(href) ?? this.add(href);
		this.ids.set(href, id);
		link.setAttributeNS(REL_NS, 'r:id', id);
		link.setAttributeNS(WORD_NS, 'w:history', '1');
		run.parentNode!.insertBefore(link, run);
		link.appendChild(run);
		this.made.set(link, href);
	}
}
