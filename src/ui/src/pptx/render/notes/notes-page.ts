/**
 * The page behind View > Notes Page: where the slide picture and the notes sit, and the artwork,
 * header, footer, date and page number around them. It follows the same rules as the notes PDF.
 *
 * @module render/notes/notes-page
 */
import {
	createDefaultNotesMaster,
	fitSlideInFrame,
	notesPlaceholderFrame,
	printPageElements,
} from 'ooxml-core/pptx';
import type {
	PageFrame,
	ParsedTableStyleMap,
	PptxElement,
	PptxNotesMaster,
	PptxSlide,
	PptxTheme,
	TextSegment,
} from 'ooxml-core/pptx';

import type { CanvasSize } from '../../types';
import { buildFieldSubstitutionContext } from '../field-context';
import type { FieldContextSources } from '../field-context';
import { masterViewPageSize } from '../master-view-pages';

const EMU_PER_PIXEL = 9525;

/** What a binding hands to `<pptx-ui-notes-page>`. */
export interface NotesPageViewState {
	slides: readonly PptxSlide[];
	/** The open slide; the host moves it on `notes-page-select`. */
	slideIndex: number;
	/** The presentation load the slides come from: notes still typed are not carried into another. */
	deckLoad?: number | undefined;
	canvasSize: CanvasSize;
	/** The deck's `p:notesSz` in CSS pixels. */
	notesSize?: CanvasSize | undefined;
	notesMaster?: PptxNotesMaster | undefined;
	templateElementsBySlideId?: Readonly<Record<string, readonly PptxElement[]>> | undefined;
	mediaDataUrls?: ReadonlyMap<string, string> | undefined;
	theme?: PptxTheme | undefined;
	tableStyleMap?: ParsedTableStyleMap | undefined;
	/** The deck's own page number start, footer texts and properties, for field runs. */
	fieldSources?:
		| Pick<FieldContextSources, 'firstSlideNumber' | 'customProperties' | 'headerFooter'>
		| undefined;
	/** Linked web pictures are drawn only when the viewer allows them. */
	linkedContent?: boolean | undefined;
	canEdit: boolean;
	/** False when the host removed the equation dialog: equations are then not changed here. */
	hasEquationDialog?: boolean | undefined;
	translate?: ((key: string) => string) | undefined;
}

/** `notes-page-change`: the notes of one slide, as plain text and as runs. It can be another than the shown one. */
export interface NotesPageChange {
	slideIndex: number;
	notes: string;
	segments: TextSegment[];
}

export interface NotesPageLayout {
	size: CanvasSize;
	/** The page without its slide picture and notes, painted like a slide. */
	page: PptxSlide;
	pageFields: ReturnType<typeof buildFieldSubstitutionContext>;
	/** The slide with its master and layout artwork. */
	slide: PptxSlide;
	slideFrame: PageFrame | undefined;
	bodyFrame: PageFrame | undefined;
}

/** Lay out the open slide's notes page, or `undefined` when the deck has no such slide. */
export function notesPageLayout(
	state: NotesPageViewState,
	now = new Date(),
): NotesPageLayout | undefined {
	const slide = state.slides[state.slideIndex];
	if (!slide) return undefined;
	const size = masterViewPageSize('notes', { slide: state.canvasSize, notes: state.notesSize });
	const notesMaster =
		state.notesMaster ??
		createDefaultNotesMaster({
			notesWidthEmu: size.width * EMU_PER_PIXEL,
			notesHeightEmu: size.height * EMU_PER_PIXEL,
		});
	const picture = notesPlaceholderFrame(notesMaster, 'sldimg', slide);
	const templates = state.templateElementsBySlideId?.[slide.id] ?? [];
	return {
		size,
		page: {
			id: `${slide.id}-notes-page`,
			rId: '',
			slideNumber: slide.slideNumber,
			elements: printPageElements({ notesMaster }, slide, true),
			backgroundColor: notesMaster.backgroundColor ?? '#ffffff',
			backgroundImage: notesMaster.backgroundImage,
		},
		pageFields: buildFieldSubstitutionContext({ ...state.fieldSources, slide, now }),
		slide: templates.length ? { ...slide, elements: [...templates, ...slide.elements] } : slide,
		slideFrame:
			picture && fitSlideInFrame(state.canvasSize.width, state.canvasSize.height, picture),
		bodyFrame: notesPlaceholderFrame(notesMaster, 'body', slide),
	};
}

/** Relative luminance of a `#rrggbb` or `rgb()` colour, or `undefined` for anything else. */
function luminance(color: string): number | undefined {
	const hex = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/iu.exec(color);
	const rgb = hex
		? hex.slice(1).map((part) => Number.parseInt(part, 16))
		: /^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/iu.exec(color)?.slice(1).map(Number);
	if (!rgb) return undefined;
	const [r = 0, g = 0, b = 0] = rgb.map((value) => {
		const unit = value / 255;
		return unit <= 0.04045 ? unit / 12.92 : ((unit + 0.055) / 1.055) ** 2.4;
	});
	return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/**
 * Whether text of `color` disappears on the page. Notes runs carry colours resolved through the
 * slide's theme, so a dark deck's notes are near white while its notes pages are white.
 */
export function isFaintOnNotesPage(color: string, background: string | undefined): boolean {
	const text = luminance(color);
	const page = luminance(background ?? '#ffffff') ?? 1;
	return text !== undefined && (Math.max(text, page) + 0.05) / (Math.min(text, page) + 0.05) < 1.6;
}
