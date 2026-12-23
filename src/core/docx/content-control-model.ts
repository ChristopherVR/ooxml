// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The model of a structured document tag (`w:sdt`, a Word content control): its kind, identity,
// lock settings and the state each kind edits. Anything not modeled stays in `sourceXml`.
import { idInRange, randomIdSource, type IdSource } from '../opc/reproducible';

export type ContentControlKind =
	| 'richText'
	| 'text'
	| 'checkbox'
	| 'dropDownList'
	| 'comboBox'
	| 'date'
	| 'picture'
	| 'group'
	| 'equation'
	| 'citation'
	| 'bibliography'
	| 'docPartObj'
	| 'docPartList'
	/** `w15:repeatingSection` ([MS-DOCX] 2.6.2), around the items it repeats. */
	| 'repeatingSection'
	/** `w15:repeatingSectionItem`, one item of a repeating section. */
	| 'repeatingSectionItem'
	| 'unknown';

/** Where the `w:sdt` sits: around runs, around paragraphs/tables, around a row, or around a cell. */
export type ContentControlLevel = 'inline' | 'block' | 'row' | 'cell';

/** `w:lock`: `sdtLocked` cannot be deleted, `contentLocked` cannot be edited, both together. */
export type ContentControlLock = 'sdtLocked' | 'contentLocked' | 'sdtContentLocked';

export interface ContentControlListItem {
	display: string;
	value: string;
}

/** A checkbox state glyph (`w14:checkedState`/`w14:uncheckedState`): a hex code point and font. */
export interface ContentControlGlyph {
	/** Hexadecimal code point, e.g. `2612`. */
	code: string;
	font?: string;
}

/** What a control was before an edit of it that is still a tracked change. */
export interface PendingControlEdit {
	/** The ids of the text revisions that edit made. */
	revisions: string[];
	/** Its state before the edit, which rejecting them gives back. */
	before: Pick<ContentControl, 'checked' | 'fullDate' | 'showingPlaceholder'>;
	/** What accepting them makes of it, where that is not what it holds now: a state, or no control. */
	after?: PendingControlEdit['before'] | 'removed';
}

export interface ContentControl {
	/** `w:sdtPr/w:id`, or a generated id when the file has none. Shared by every run in the control. */
	id: string;
	level: ContentControlLevel;
	kind: ContentControlKind;
	/** `w:alias`, the title Word shows on the control's tab. */
	alias?: string;
	/** `w:tag`. */
	tag?: string;
	/** `w15:appearance`; an omitted value uses the bounding box appearance. */
	appearance?: 'boundingBox' | 'tags' | 'hidden';
	lock?: ContentControlLock;
	/** `w:showingPlcHdr`: the content is the placeholder, not a value. */
	showingPlaceholder?: boolean;
	/** `w:text/@w:multiLine`. */
	multiLine?: boolean;
	/** `w14:checkbox/w14:checked`. */
	checked?: boolean;
	checkedGlyph?: ContentControlGlyph;
	uncheckedGlyph?: ContentControlGlyph;
	/** `w:dropDownList`/`w:comboBox` `w:listItem` entries, in order. */
	items?: ContentControlListItem[];
	/** `w:date/w:dateFormat`, a Word date picture such as `dd MMMM yyyy`. */
	dateFormat?: string;
	/** `w:date/w:lid`, a language tag such as `en-US`. */
	dateLocale?: string;
	/** `w:date/@w:fullDate`, an ISO date-time. */
	fullDate?: string;
	/**
	 * The gallery of a `docPartList` control and its category (empty: every category), once changed
	 * here; `controlGallery` reads what the control names.
	 */
	gallery?: string;
	galleryCategory?: string;
	/** The control carries `w:dataBinding`: kept verbatim, its custom XML part is not synchronized. */
	dataBound?: boolean;
	/** `w:temporary`: Word removes the control once the user edits it. */
	temporary?: boolean;
	/** `w:placeholder/w:docPart`: the glossary entry that holds the control's placeholder text. */
	placeholder?: string;
	/** The text of that glossary entry, which the control shows while it is empty (read only). */
	placeholderText?: string;
	/** A tracked edit of a cell's or paragraph's control; no file format holds it, so it is not saved. */
	pendingEdit?: PendingControlEdit;
	/** Verbatim `w:sdtPr`, used to recreate the control and to keep what is not modeled. */
	sourceXml?: string;
	/** Verbatim `w:sdtEndPr` (the formatting of the control's end), kept when it is recreated. */
	endSourceXml?: string;
}

/** A content control surrounding a row or cell is read and preserved; the model keeps its fields. */
export const isContentControlLocked = (
	control: ContentControl | undefined,
	scope: 'content' | 'control',
): boolean => {
	if (!control?.lock) return false;
	return scope === 'content'
		? control.lock === 'contentLocked' || control.lock === 'sdtContentLocked'
		: control.lock === 'sdtLocked' || control.lock === 'sdtContentLocked';
};

/**
 * A control id that is not in `used`: Word uses signed 32-bit integers, so 1 to 2^31 - 1, drawn
 * at random as Word does unless `ids` is a save's reproducible source.
 */
export function freshControlId(used: ReadonlySet<string>, ids: IdSource = randomIdSource): string {
	let id: string;
	do id = String(idInRange(ids, 1, 2 ** 31 - 1));
	while (used.has(id));
	return id;
}
