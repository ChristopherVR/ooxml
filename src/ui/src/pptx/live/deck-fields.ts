/**
 * The open deck as an editor holds it, apart from its package, and how it takes over a newer
 * version of its file (`ooxml-core/pptx/editor/live`).
 *
 * Every binding keeps the same values in its own state. It hands them over as {@link LiveDeckFields}
 * and gets the values to show back; one that others left alone is still the same object, so nothing
 * that depends on it is drawn again.
 */
import type {
	ParsedTableStyleMap,
	PptxAppProperties,
	PptxCommentAuthor,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxCustomShow,
	PptxData,
	PptxElement,
	PptxEmbeddedFont,
	PptxHandoutMaster,
	PptxHeaderFooter,
	PptxLayoutOption,
	PptxModernCommentAuthor,
	PptxModifyVerifier,
	PptxNotesMaster,
	PptxPresentationProperties,
	PptxSection,
	PptxSlide,
	PptxSlideMaster,
	PptxTagCollection,
	PptxTheme,
	PptxThemeOption,
	PptxViewProperties,
	SignatureSummary,
} from 'ooxml-core/pptx';
import type { DeckVersion } from 'ooxml-core/pptx/editor/live';

import { keepCaptions } from '../render/show-updates';
import type { MasterPackage } from '../render/master-package-history';
import { historyTheme, type HistoryTheme } from '../render/theme-history';

interface PixelSize {
	width: number;
	height: number;
}

export interface LiveDeckFields {
	slides: PptxSlide[];
	/** The shapes of the layout and master behind each slide, by slide id. */
	templates: Record<string, PptxElement[]>;
	sections: PptxSection[];
	customShows: PptxCustomShow[];
	canvasSize: PixelSize;
	slideSize: { widthEmu: number; heightEmu: number; type: string } | undefined;
	notesCanvasSize: PixelSize | undefined;
	firstSlideNumber: number | undefined;
	theme: PptxTheme | undefined;
	themeColorMap: Record<string, string> | undefined;
	themeOptions: PptxThemeOption[];
	layoutOptions: PptxLayoutOption[];
	slideMasters: PptxSlideMaster[];
	notesMaster: PptxNotesMaster | undefined;
	handoutMaster: PptxHandoutMaster | undefined;
	headerFooter: PptxHeaderFooter;
	presentationProperties: PptxPresentationProperties;
	viewProperties: PptxViewProperties | undefined;
	coreProperties: PptxCoreProperties | undefined;
	appProperties: PptxAppProperties | undefined;
	customProperties: PptxCustomProperty[];
	tagCollections: PptxTagCollection[];
	tableStyleMap: ParsedTableStyleMap | undefined;
	tableStylesDefaultId: string | undefined;
	embeddedFonts: PptxEmbeddedFont[];
	hasMacros: boolean;
	signatures: SignatureSummary | undefined;
	modifyVerifier: PptxModifyVerifier | undefined;
	commentAuthors: PptxCommentAuthor[];
	modernCommentAuthors: PptxModernCommentAuthor[];
}

/** What a binding has: it leaves out what it does not keep. */
export type OpenDeckFields = Pick<LiveDeckFields, 'slides' | 'templates'> & Partial<LiveDeckFields>;

/** An undo or redo step: the slides, and whichever other parts the binding records with them. */
export interface LiveDeckStep {
	slides: readonly PptxSlide[];
	templates: Readonly<Record<string, PptxElement[]>>;
	/** The slide the step was recorded on. */
	activeSlideIndex?: number | undefined;
	sections?: PptxSection[] | undefined;
	theme?: HistoryTheme | undefined;
	themeColorMap?: Record<string, string> | undefined;
	slideMasters?: readonly PptxSlideMaster[] | undefined;
	/** The package of a Slide Master view command; a version brings another, so it is dropped. */
	masterPackage?: MasterPackage | undefined;
	notesMaster?: PptxNotesMaster | undefined;
	handoutMaster?: PptxHandoutMaster | undefined;
	headerFooter?: PptxHeaderFooter | undefined;
	presentationProperties?: PptxPresentationProperties | undefined;
	customShows?: PptxCustomShow[] | undefined;
	coreProperties?: PptxCoreProperties | undefined;
	appProperties?: PptxAppProperties | undefined;
	customProperties?: PptxCustomProperty[] | undefined;
	tagCollections?: PptxTagCollection[] | undefined;
	canvasSize?: PixelSize | undefined;
}

/** A step as it comes back; it has the parts the step had. */
export type RewrittenStep = Omit<LiveDeckStep, 'slides' | 'templates'> & {
	slides: PptxSlide[];
	templates: Record<string, PptxElement[]>;
};

const EMU_PER_PIXEL = 9525;
const isSize = (value: number | undefined): value is number =>
	typeof value === 'number' && value > 0;

type OtherFields = Omit<LiveDeckFields, 'slides' | 'templates'>;

/** The values a binding would install for `data`. */
export function deckFieldsOf(
	data: PptxData,
	tableStyleMap: ParsedTableStyleMap | undefined,
): OtherFields {
	const { widthEmu, heightEmu, notesWidthEmu, notesHeightEmu } = data;
	return {
		sections: data.sections ?? [],
		customShows: data.customShows ?? [],
		canvasSize: { width: data.width, height: data.height },
		slideSize:
			isSize(widthEmu) && isSize(heightEmu)
				? { widthEmu, heightEmu, type: data.slideSizeType ?? '' }
				: undefined,
		notesCanvasSize:
			isSize(notesWidthEmu) && isSize(notesHeightEmu)
				? {
						width: Math.round(notesWidthEmu / EMU_PER_PIXEL),
						height: Math.round(notesHeightEmu / EMU_PER_PIXEL),
					}
				: undefined,
		firstSlideNumber: data.firstSlideNumber,
		theme: data.theme,
		themeColorMap: data.themeColorMap,
		themeOptions: data.themeOptions ?? [],
		layoutOptions: data.layoutOptions ?? [],
		slideMasters: data.slideMasters ?? [],
		notesMaster: data.notesMaster,
		handoutMaster: data.handoutMaster,
		headerFooter: data.headerFooter ?? {},
		presentationProperties: data.presentationProperties ?? {},
		viewProperties: data.viewProperties,
		coreProperties: data.coreProperties,
		appProperties: data.appProperties,
		customProperties: data.customProperties ?? [],
		tagCollections: data.tags ?? [],
		tableStyleMap,
		tableStylesDefaultId: data.tableStylesDefaultId,
		embeddedFonts: data.embeddedFonts ?? [],
		hasMacros: data.hasMacros === true,
		signatures: data.signatures,
		modifyVerifier: data.modifyVerifier,
		commentAuthors: data.commentAuthors ?? [],
		modernCommentAuthors: data.modernCommentAuthors ?? [],
	};
}

export interface VersionFields {
	/** What the editor shows now. */
	readonly fields: LiveDeckFields;
	/** Brings an undo or redo step to the version. */
	step(step: LiveDeckStep): RewrittenStep;
	/** Where the slide at `index` of `slides` is after {@link step} or in {@link fields}. */
	slideAt(slides: readonly PptxSlide[], index: number, now: readonly PptxSlide[]): number;
	/** Whether the shape is still there, so that it can stay selected. */
	hasElement(id: string): boolean;
}

/** `was` and `now` are the two readings of `version`, as {@link deckFieldsOf} gives them. */
export function versionFields(
	version: Pick<DeckVersion, 'shown' | 'rewrite'>,
	was: OtherFields,
	now: OtherFields,
	open: OpenDeckFields,
): VersionFields {
	const { rewrite, shown } = version;
	const fields = { ...shown } as LiveDeckFields;
	const take = <K extends keyof OtherFields>(key: K): void => {
		const own = key in open ? (open as LiveDeckFields)[key] : was[key];
		// These name slides by what the package calls them, which a save may have assigned.
		const before = key === 'sections' || key === 'customShows' ? own : was[key];
		(fields as OtherFields)[key] = rewrite.value(before, now[key], own, own);
	};
	for (const key of Object.keys(now) as (keyof OtherFields)[]) take(key);
	// No file holds captions, so a version says nothing about them.
	if (open.presentationProperties)
		fields.presentationProperties = keepCaptions(
			fields.presentationProperties,
			open.presentationProperties,
		);

	const themeOf = ({ theme, slideMasters }: Pick<OtherFields, 'theme' | 'slideMasters'>) =>
		historyTheme(theme, slideMasters);
	const themes = {
		was: themeOf(was),
		now: themeOf(now),
		open: themeOf({ theme: was.theme, slideMasters: was.slideMasters, ...open } as OtherFields),
	};
	// The steps share these values, or hold equal copies of them; each is brought along once.
	const known = new Map<string, WeakMap<object, unknown>>();
	const unchanged = new Map<string, boolean>();
	const isUnchanged = (key: string, before: unknown, next: unknown): boolean => {
		let result = unchanged.get(key);
		if (result === undefined) {
			const asked = {};
			result = rewrite.value<unknown>(before, next, asked, asked) === asked;
			unchanged.set(key, result);
		}
		return result;
	};
	const bring = <T>(key: string, before: T, next: T, own: T, current: T): T => {
		if (isUnchanged(key, before, next)) return current;
		if (typeof current !== 'object' || current === null)
			return rewrite.value(before, next, own, current);
		let results = known.get(key);
		if (!results) known.set(key, (results = new WeakMap()));
		if (!results.has(current)) results.set(current, rewrite.value(before, next, own, current));
		return results.get(current) as T;
	};
	const slideAt: VersionFields['slideAt'] = (slides, index, after) => {
		const id = slides[index]?.id;
		const found = after.findIndex((slide) => slide.id === id);
		return found >= 0 ? found : Math.max(0, Math.min(index, after.length - 1));
	};
	let ids: Set<string> | undefined;
	const allIds = (): Set<string> => {
		const found = new Set<string>();
		const add = (elements: readonly PptxElement[] | undefined): void => {
			for (const element of elements ?? []) {
				found.add(element.id);
				if (element.type === 'group') add(element.children);
			}
		};
		for (const { elements } of fields.slides) add(elements);
		Object.values(fields.templates).forEach(add);
		return found;
	};
	return {
		fields,
		slideAt,
		hasElement: (id) => (ids ??= allIds()).has(id),
		step(step) {
			const slides = rewrite.slides(step.slides, true);
			const result: RewrittenStep = {
				...step,
				slides,
				templates: rewrite.templates(step.templates, true),
			};
			if ('masterPackage' in step) result.masterPackage = undefined;
			if (step.activeSlideIndex !== undefined)
				result.activeSlideIndex = slideAt(step.slides, step.activeSlideIndex, slides);
			if ('theme' in step)
				result.theme = bring('theme', themes.was, themes.now, themes.open, step.theme);
			for (const key of [
				'sections',
				'themeColorMap',
				'slideMasters',
				'notesMaster',
				'handoutMaster',
				'headerFooter',
				'presentationProperties',
				'customShows',
				'coreProperties',
				'appProperties',
				'customProperties',
				'tagCollections',
				'canvasSize',
			] as const) {
				if (!(key in step)) continue;
				const own = key in open ? open[key] : was[key];
				(result as unknown as Record<string, unknown>)[key] = bring<unknown>(
					key,
					was[key],
					now[key],
					own,
					step[key],
				);
			}
			return result;
		},
	};
}
