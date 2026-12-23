// Tracked formatting of RTF text and paragraphs: `\crauth` and `\prauth` say who changed it, and
// `{\*\oldcprops ...}` and `{\*\oldpprops ...}` hold the properties before the change (RTF 1.9.1,
// "Old Properties"). The prior properties are kept as the XML the writer records them with.
import type { Paragraph, Revision } from '../model';
import { newParagraphProperties } from '../write-paragraph-mark';
import { setRunProperties } from '../write-run';
import { buildXml, first, makeW, parseXml, WORD_NS, type XmlDocument } from '../xml';
import type { RtfFormatting } from './rtf-format';
import type { RtfRevisions } from './rtf-revisions';
import type { RtfState } from './rtf-story';
import type { RtfControl, RtfGroup } from './rtf-syntax';

/** Every run and paragraph writes the prior properties again, so a file cannot ask for any number. */
export const MAX_FORMAT_CHANGES = 20_000;

export interface RtfFormatChange {
	author?: number;
	date?: number;
	/** The prior `w:rPr` or `w:pPr`; without it there is nothing to go back to. */
	previousXml?: string;
}

const CONTROLS = new Map<string, ['runChange' | 'paraChange', 'author' | 'date']>([
	['crauth', ['runChange', 'author']],
	['crdate', ['runChange', 'date']],
	['prauth', ['paraChange', 'author']],
	['prdate', ['paraChange', 'date']],
]);

export interface RtfStyleIds {
	paragraph: ReadonlyMap<number, string>;
	character: ReadonlyMap<number, string>;
	lists: ReadonlyMap<number, number>;
}

export class RtfFormatChanges {
	private readonly doc: XmlDocument = parseXml(`<w:p xmlns:w="${WORD_NS}"/>`);
	private count = 0;
	/** Changes were left out because there were too many. */
	limited = false;

	constructor(
		private readonly formatting: RtfFormatting,
		private readonly styles: RtfStyleIds,
		private readonly revisions: RtfRevisions,
	) {}

	/** Reads who changed the formatting and when; false for any other control. */
	read({ word, value }: RtfControl, state: RtfState): boolean {
		const [change, part] = CONTROLS.get(word) ?? [];
		if (!change || !part) return false;
		if (value !== undefined) state[change] = { ...state[change], [part]: value };
		return true;
	}

	/** Reads an old-properties group into the state it stands in. */
	previous(kind: 'oldcprops' | 'oldpprops', group: RtfGroup, state: RtfState): void {
		// The group holds what reverts the current formatting; `\plain` and `\pard` start it anew.
		const old: RtfState = { ...state, run: { ...state.run }, para: { ...state.para } };
		for (const item of group.items) {
			if (item.kind !== 'control' || this.read(item, state)) continue;
			if (kind === 'oldcprops') this.oldRun(item, old);
			else this.oldParagraph(item, old);
		}
		if (kind === 'oldcprops')
			state.runChange = { ...state.runChange, previousXml: this.runXml(old) };
		else state.paraChange = { ...state.paraChange, previousXml: this.paragraphXml(old) };
	}

	private oldRun(item: RtfControl, old: RtfState): void {
		if (item.word === 'plain') {
			old.run = {};
			delete old.characterStyle;
		} else if (item.word === 'cs') {
			const id = this.styles.character.get(item.value ?? -1);
			if (id) old.characterStyle = id;
			else delete old.characterStyle;
		} else this.formatting.apply(item, old.run, {});
	}

	private oldParagraph(item: RtfControl, old: RtfState): void {
		const { word, value } = item;
		if (word === 'pard') {
			old.para = {};
			old.level = 0;
			delete old.style;
			delete old.numId;
		} else if (word === 's') {
			const id = this.styles.paragraph.get(value ?? -1);
			if (id) old.style = id;
			else delete old.style;
		} else if (word === 'ls') {
			const id = this.styles.lists.get(value ?? -1);
			if (id) old.numId = id;
			else delete old.numId;
		} else if (word === 'ilvl') {
			if (value !== undefined && value >= 0 && value < 9) old.level = value;
		} else this.formatting.apply(item, {}, old.para);
	}

	private runXml({ run, characterStyle }: RtfState): string {
		const node = makeW(this.doc, 'r');
		setRunProperties(this.doc, node, {
			...run,
			text: '',
			...(characterStyle && { style: characterStyle }),
		});
		return buildXml(first(node, 'rPr') ?? makeW(this.doc, 'rPr'));
	}

	private paragraphXml({ para, style, numId, level }: RtfState): string {
		const paragraph: Paragraph = {
			...para,
			type: 'paragraph',
			id: '',
			runs: [],
			...(style && { style }),
			...(numId && { numbering: { numId, level } }),
		};
		return buildXml(newParagraphProperties(this.doc, paragraph));
	}

	private take(
		change: RtfFormatChange | undefined,
	): change is RtfFormatChange & { previousXml: string } {
		if (!change?.previousXml) return false;
		if (this.count >= MAX_FORMAT_CHANGES) {
			this.limited = true;
			return false;
		}
		this.count++;
		return true;
	}

	/** The formatting change of text in `state`. */
	run(state: RtfState): Revision | undefined {
		const change = state.runChange;
		if (!this.take(change)) return undefined;
		return {
			kind: 'formatChange',
			...this.revisions.by(change),
			previousRunPropertiesXml: change.previousXml,
		};
	}

	/** The formatting change of a paragraph that ends in `state`. */
	paragraph(state: RtfState): Revision | undefined {
		const change = state.paraChange;
		if (!this.take(change)) return undefined;
		return {
			kind: 'paragraphChange',
			...this.revisions.by(change),
			previousParagraphPropertiesXml: change.previousXml,
		};
	}
}
