import { buildHomePanel } from './ribbon-home';
import {
	buildDataPanel,
	buildDesignPanel,
	buildHelpPanel,
	buildInsertPanel,
	buildProcessPanel,
	buildReviewPanel,
} from './ribbon-other-tabs';
import { buildDeveloperPanel } from './ribbon-developer';
import { buildShapeFormatPanel } from './ribbon-shape-format';
import {
	buildChartDesignPanel,
	buildContainerFormatPanel,
	buildPictureFormatPanel,
} from './ribbon-contextual-formats';
import { buildOrgChartPanel } from './ribbon-org-chart';
import { buildSwimlanePanel } from './ribbon-swimlane';
import { buildViewPanel } from './ribbon-view';
import { createTellMe } from './viewer-tell-me';

export type { VisioRibbonAction } from './ribbon-action';

type PanelBuilder = (doc: Document, panel: HTMLElement) => void;

/** Visio's ribbon tab order. File (backstage) belongs to the host application. */
export const RIBBON_TABS = [
	['home', 'Home', buildHomePanel],
	['insert', 'Insert', buildInsertPanel],
	['design', 'Design', buildDesignPanel],
	['data', 'Data', buildDataPanel],
	['process', 'Process', buildProcessPanel],
	['review', 'Review', buildReviewPanel],
	['view', 'View', buildViewPanel],
	// Off until Options > Customize Ribbon shows it, as in Visio.
	['developer', 'Developer', buildDeveloperPanel],
	['help', 'Help', buildHelpPanel],
	// Contextual: shown only for a matching selection (viewer-contextual-tabs.ts).
	['shape-format', 'Shape Format', buildShapeFormatPanel],
	['picture-format', 'Picture Format', buildPictureFormatPanel],
	['container-format', 'Container Format', buildContainerFormatPanel],
	['chart-design', 'Chart Design', buildChartDesignPanel],
	// Contextual: shown while a cross-functional flowchart is selected.
	['cross-functional', 'Cross-Functional Flowchart', buildSwimlanePanel],
	// Contextual: shown while an org chart position is selected.
	['org-chart', 'Org Chart', buildOrgChartPanel],
] as const;
export type RibbonTab = (typeof RIBBON_TABS)[number][0];

/** The tabs that show only for a matching selection: their tab starts hidden. */
const CONTEXTUAL: ReadonlySet<string> = new Set([
	'shape-format',
	'picture-format',
	'container-format',
	'chart-design',
	'cross-functional',
	'org-chart',
]);

/**
 * Dispatched (bubbling) from the ribbon after panels got their commands, with the new panels in
 * `detail.panels`. The viewer answers by preparing them as it prepared the ribbon (KeyTips,
 * language, capabilities) and rendering its state into them.
 */
export const RIBBON_PANELS_BUILT = 'visio-ribbon-panels-built';
export type RibbonPanelsBuiltEvent = CustomEvent<{ panels: readonly HTMLElement[] }>;

/** The builder of each panel whose commands are not built yet. */
const pending = new WeakMap<HTMLElement, PanelBuilder>();

const pendingPanels = (ribbon: HTMLElement): HTMLElement[] =>
	[...ribbon.children].filter(
		(child): child is HTMLElement => child instanceof HTMLElement && pending.has(child),
	);

/** Builds the `panels` that are still empty shells and announces them. */
function build(ribbon: HTMLElement, panels: readonly HTMLElement[]): void {
	const built: HTMLElement[] = [];
	for (const panel of panels) {
		const builder = pending.get(panel);
		if (!builder) continue;
		pending.delete(panel);
		builder(panel.ownerDocument, panel);
		built.push(panel);
	}
	if (built.length)
		ribbon.dispatchEvent(
			new CustomEvent(RIBBON_PANELS_BUILT, { bubbles: true, detail: { panels: built } }),
		);
}

/** True while `panel` is a shell whose commands are built the first time it shows. */
export function ribbonPanelPending(panel: Element): boolean {
	return pending.has(panel as HTMLElement);
}

/** Builds the commands of tab `tab` now, if they are not built yet. */
export function buildRibbonPanel(ribbon: HTMLElement, tab: string): void {
	const panel = pendingPanels(ribbon).find((candidate) => candidate.dataset.ribbonTab === tab);
	if (panel) build(ribbon, [panel]);
}

/**
 * Builds every panel still waiting, for what needs the whole command set at once: Tell me lists
 * every command, with the state the viewer gives it.
 */
export function buildRibbonPanels(ribbon: HTMLElement): void {
	build(ribbon, pendingPanels(ribbon));
}

/**
 * Builds a panel whenever the shared ribbon unhides it other than by a picked tab (a tab chosen in
 * code, the next tab taking over from a hidden one, the peek of a collapsed ribbon), until the
 * returned function is called. A tab chosen while nothing watched is built at once.
 */
export function watchRibbonPanels(ribbon: HTMLElement): () => void {
	buildRibbonPanel(ribbon, (ribbon as HTMLElement & { selected?: string }).selected ?? '');
	const Observer = ribbon.ownerDocument.defaultView?.MutationObserver;
	if (!Observer) return () => undefined;
	const observer = new Observer(() => {
		build(
			ribbon,
			pendingPanels(ribbon).filter((panel) => !panel.hidden),
		);
		if (!pendingPanels(ribbon).length) observer.disconnect();
	});
	for (const panel of pendingPanels(ribbon))
		observer.observe(panel, { attributes: true, attributeFilter: ['hidden'] });
	return () => observer.disconnect();
}

/**
 * The Visio ribbon on the shared `office-ui-ribbon`: File, one panel per tab and Tell me (the
 * Quick Access Toolbar is in the title bar, `title-bar.ts`). The shared element owns the tab row, selection and arrow-key movement;
 * commands emit `ribbon-action` events for the router.
 *
 * Home's commands are built at once; every other panel starts as an empty shell (the shared
 * ribbon draws the tab row from the panels' labels) and gets its commands the first time it
 * shows, so opening a drawing does not build the eight tabs and six contextual tabs nobody has
 * looked at yet.
 */
export function createRibbon(doc: Document): HTMLElement {
	const ribbon = doc.createElement('office-ui-ribbon');
	ribbon.className = 'toolbar';
	ribbon.setAttribute('role', 'group');
	ribbon.setAttribute('aria-label', 'Diagram controls');
	ribbon.setAttribute('label', 'Ribbon');
	ribbon.setAttribute('selected', 'home');
	ribbon.setAttribute('collapsible', '');
	const tellMe = createTellMe(doc);
	tellMe.slot = 'search';
	ribbon.append(tellMe);
	for (const [key, name, builder] of RIBBON_TABS) {
		const panel = doc.createElement('div');
		panel.className = 'ribbon-content';
		panel.id = `${key}-panel`;
		panel.dataset.ribbonTab = key;
		panel.dataset.label = name;
		if (CONTEXTUAL.has(key)) {
			panel.dataset.contextual = '';
			panel.dataset.tabHiddenBy = 'contextual';
			panel.setAttribute('data-tab-hidden', '');
		}
		if (key === 'developer') {
			panel.dataset.tabHiddenBy = 'options';
			panel.setAttribute('data-tab-hidden', '');
		}
		pending.set(panel, builder);
		ribbon.append(panel);
	}
	// Home opens first, and its controls are the ones the contextual tabs mirror and every
	// module finds first by id, so it is always built, even while a host or Options hides it.
	buildRibbonPanel(ribbon, 'home');
	// A picked tab is built before the shared ribbon shows it; `watchRibbonPanels` sees the others.
	ribbon.addEventListener('office-ribbon-select', (event) =>
		buildRibbonPanel(ribbon, (event as CustomEvent<{ tab: string }>).detail.tab),
	);
	return ribbon;
}
