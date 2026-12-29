/**
 * The ribbon half of "Tell me what you want to do": every command on the fixed ribbon tabs,
 * built from the one control catalogue (`RIBBON_GROUPS`) so a command added to the ribbon is
 * findable without a second list, plus the search terms people type for the common ones.
 *
 * A ribbon entry's command is `ribbon:<control id>`; the shared title bar runs it by opening the
 * control's tab and pressing the control (`runRibbonControl`), so it reaches every binding.
 *
 * @module render/command-search-ribbon
 */
import { RIBBON_GROUPS } from './customization/ribbon-control-ids';
import { TOOLBAR_TABS } from './toolbar-actions';

/** The prefix of a command the title bar runs on the ribbon itself. */
export const RIBBON_SEARCH_COMMAND_PREFIX = 'ribbon:';

/** The fields of a search entry this module fills (see `CommandSearchEntry`). */
export interface RibbonSearchEntry {
	labelKey: string;
	/** English catalogue label, shown when `labelKey` has no translation. */
	label: string;
	command: string;
	/** The tab and group, `[tab label key, English group label]`. */
	location: readonly [tabKey: string, group: string];
	keywords: readonly string[];
}

/** Tabs that are always on the ribbon; a contextual tab's commands need its selection first. */
const FIXED_TABS: ReadonlyMap<string, string> = new Map(
	TOOLBAR_TABS.filter((tab) => tab.id !== 'file').map((tab) => [tab.id, tab.labelKey]),
);

/**
 * Words people type for a command, keyed by control id (and by the shared command ids of the
 * curated entries). English search aids only: they are matched, never shown.
 */
export const COMMAND_SEARCH_KEYWORDS: Readonly<Record<string, readonly string[]>> = {
	'home.slides.newSlide': ['add slide', 'insert slide', 'slide'],
	'home.slides.layout': ['slide layout', 'layouts'],
	'home.slides.section': ['sections'],
	'home.font.fontFamily': ['typeface', 'font name', 'font family'],
	'home.font.fontSize': ['text size', 'size'],
	'home.font.fontColor': ['text color', 'colour', 'font colour'],
	'home.paragraph.bullets': ['list', 'bulleted list'],
	'home.paragraph.numbering': ['numbered list', 'list'],
	'home.drawing.shapes': ['shape', 'rectangle', 'circle', 'arrow', 'line'],
	'home.drawing.arrange': ['order', 'layer', 'bring to front', 'send to back'],
	'home.editing.find': ['search', 'look for'],
	'home.editing.replace': ['find and replace', 'substitute'],
	'insert.images.pictures': ['picture', 'image', 'photo', 'graphic'],
	'insert.illustrations.shapes': ['shape', 'rectangle', 'circle', 'arrow', 'line'],
	'insert.illustrations.chart': ['graph', 'diagram', 'plot'],
	'insert.illustrations.smartArt': ['diagram', 'org chart', 'organization chart'],
	'insert.tables.table': ['grid', 'cells'],
	'insert.text.textBox': ['text', 'type'],
	'insert.text.headerFooter': ['footer', 'header', 'page number'],
	'insert.text.slideNumber': ['page number', 'numbering'],
	'insert.media.video': ['movie', 'film', 'clip'],
	'insert.media.audio': ['sound', 'music'],
	'insert.links.link': ['hyperlink', 'url', 'web address'],
	'insert.comments.comment': ['note', 'remark', 'review'],
	'design.themes.browseThemes': ['theme', 'template', 'style'],
	'design.customize.slideSize': ['page size', 'aspect ratio', 'widescreen', '4:3'],
	'design.customize.formatBackground': ['background', 'slide background'],
	'transitions.transitionToThisSlide.gallery': ['transition', 'slide transition', 'effect'],
	'transitions.timing.applyToAll': ['transition', 'all slides'],
	'animations.animation.gallery': ['animation', 'animate', 'effect', 'entrance'],
	'animations.advancedAnimation.addAnimation': ['animation', 'animate', 'effect'],
	'animations.advancedAnimation.animationPane': ['animation pane', 'animations'],
	'slideShow.startSlideShow.fromBeginning': ['present', 'presentation', 'play', 'start show'],
	'slideShow.startSlideShow.fromCurrent': ['present', 'presentation', 'play'],
	'review.proofing.spelling': ['spell check', 'spellcheck', 'typo'],
	'review.compare.markAllRead': ['unread comments', 'new comments', 'unread changes'],
	'review.compare.showChanges': ['unread changes', 'who changed', 'activity'],
	'review.ink.deleteSlide': ['remove ink', 'drawing', 'pen'],
	'review.ink.deleteAll': ['remove ink', 'drawing', 'pen'],
	'view.presentationViews.notesPage': ['notes', 'speaker notes'],
	'view.show.notes': ['speaker notes'],
	'view.masterViews.slideMaster': ['master', 'template'],
	'format.bold': ['font', 'strong', 'heavy'],
	'format.italic': ['font', 'slant', 'emphasis'],
	'format.underline': ['font'],
	'format.clear': ['font', 'reset formatting', 'plain text'],
	'insert.image': ['picture', 'photo', 'graphic'],
	'insert.shape': ['rectangle', 'circle', 'arrow'],
	'insert.chart': ['graph', 'plot'],
	'insert.smartArt': ['diagram', 'org chart'],
	'insert.media': ['video', 'audio', 'movie', 'sound'],
	'insert.link': ['hyperlink', 'url'],
	'design.browseThemes': ['theme', 'template', 'style'],
	'design.slideSize': ['page size', 'aspect ratio', 'widescreen'],
	'view.slideSorter': ['reorder slides', 'overview', 'all slides'],
	'slideShow.fromBeginning': ['present', 'presentation', 'play', 'start show'],
	'review.spelling': ['spell check', 'spellcheck', 'typo'],
	'arrange.bringToFront': ['order', 'layer', 'arrange'],
	'arrange.sendToBack': ['order', 'layer', 'arrange'],
};

/** Query words that should also find their synonyms (`picture` finds "Insert Image"). */
export const COMMAND_SEARCH_SYNONYMS: Readonly<Record<string, readonly string[]>> = {
	picture: ['image', 'photo'],
	pictures: ['image', 'photo'],
	image: ['picture', 'photo'],
	photo: ['picture', 'image'],
	colour: ['color'],
	color: ['colour'],
	graph: ['chart'],
	movie: ['video'],
	sound: ['audio'],
	hyperlink: ['link'],
	delete: ['remove'],
	remove: ['delete'],
	add: ['insert', 'new'],
	insert: ['add', 'new'],
};

/**
 * Drop the catalogue's documentation notes, "Slide templates (New Slide menu entry)", and its
 * "gallery" suffix ("Transition gallery" is the Transition command).
 */
function displayLabel(label: string): string {
	return label
		.replace(/(?<!\s)\s*\([^)]*\)\s*$/u, '')
		.replace(/(?<!\s)\s+gallery$/iu, '')
		.trim();
}

/** Commands whose name in the catalogue is not the name of their label. */
const LABEL_KEYS: Readonly<Record<string, string>> = {
	'review.ink.deleteSlide': 'pptx.review.deleteInkSlide',
	'review.ink.deleteAll': 'pptx.review.deleteInkAll',
};

/** A control's own translation key, when the ribbon names its label after the control. */
function controlLabelKey(id: string): string {
	return LABEL_KEYS[id] ?? `pptx.ribbon.${id.split('.')[2] ?? ''}`;
}

function buildRibbonEntries(): RibbonSearchEntry[] {
	const entries: RibbonSearchEntry[] = [];
	for (const group of RIBBON_GROUPS) {
		const tabKey = FIXED_TABS.get(group.tab);
		if (!tabKey) {
			continue;
		}
		for (const control of group.controls) {
			entries.push({
				labelKey: controlLabelKey(control.id),
				label: displayLabel(control.label),
				command: `${RIBBON_SEARCH_COMMAND_PREFIX}${control.id}`,
				location: [tabKey, group.label],
				keywords: COMMAND_SEARCH_KEYWORDS[control.id] ?? [],
			});
		}
	}
	return entries;
}

/** Every command on the fixed ribbon tabs, in ribbon order. */
export const RIBBON_COMMAND_SEARCH_ENTRIES: readonly RibbonSearchEntry[] = buildRibbonEntries();
