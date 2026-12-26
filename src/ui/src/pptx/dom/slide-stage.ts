/* oxlint-disable eslint/one-var -- pervasive pre-existing pattern in this file
   (many independent short-lived `const`s assembling the render context and
   the stage node); merging them isn't a style choice here. */
import type {
	ParsedTableStyleMap,
	PptxChartData,
	PptxElement,
	PptxSlide,
	PptxThemeColorScheme,
	PptxThemeFontScheme,
	PptxThemeFormatScheme,
} from 'ooxml-core/pptx';
import type {
	CanvasSize,
	ChartPartRef,
	ElementAnimationState,
	FieldSubstitutionContext,
	SlideFindHighlights,
	ZoomNavigationTarget,
} from '../index';
import {
	actionAffordanceLabels,
	applyElementActionAffordances,
	guardElementRender,
	applyRenderedElementAccessibility,
	deviceStrokeStageStyle,
	elementHitTargetStyle,
	getSlideBackgroundStyle,
	isElementRendered,
	linkedContentView,
	isTemplateElementId,
	resolveStageEdgeBleeds,
	shouldRenderHitTarget,
	stripElementIdMarkers,
} from '../index';
import type { ElementRenderErrorHandler, ElementRenderFailures } from '../index';

import type { Translator } from '../i18n/translator';
import { buildActiveXControlsOverlay } from './activex-controls-overlay';
import { createEl } from './dom';
import { disposeMediaControlBars } from '../render/media-control-bar';
import { disposeChartPixelSubscriptions } from './chart-pixel-subscriptions';
import type { ChartPartSelection, ElementRenderContext, ElementRendererRegistry } from './types';

export interface SlideStageOptions {
	/** Accessible reading surface with media controls, without authoring overlays. */
	reading?: boolean;
	document: Document;
	slide: PptxSlide;
	/**
	 * This viewer draws the deck's linked web content (`resolveExternalContentView`). Unless it
	 * is `true` the stage draws the slide through `withholdLinkedContent`, so nothing it renders
	 * makes the browser contact the linked servers. Callbacks still receive the model's own
	 * elements.
	 */
	linkedContent?: boolean | undefined;
	canvasSize: CanvasSize;
	mediaDataUrls: ReadonlyMap<string, string>;
	/** Optional presentation theme colour scheme for element renderers. */
	colorScheme?: PptxThemeColorScheme;
	/** Optional presentation theme font scheme for table-style font resolution. */
	fontScheme?: PptxThemeFontScheme;
	/** Optional presentation theme format scheme for table-style theme references. */
	formatScheme?: PptxThemeFormatScheme;
	/** Optional parsed table-style definitions for theme-aware table rendering. */
	tableStyleMap?: ParsedTableStyleMap;
	fieldContext?: FieldSubstitutionContext;
	/** The Find bar's matches, marked in the elements' text (`findTextHighlightsByElement`). */
	findHighlights?: SlideFindHighlights;
	registry: ElementRendererRegistry;
	t: Translator;
	/** Scale applied via CSS transform (default 1). */
	scale?: number;
	/**
	 * Grid dot/line spacing in CSS px for the View > Grid overlay (`.pptxv-showGrid`),
	 * derived by the caller from the deck's authored `viewProperties.gridSpacing`
	 * via `computeGridSpacingPx`. Defaults to 10px (this binding's existing grid
	 * step) when omitted.
	 */
	gridSpacingPx?: number;
	/** Opt-in WebGL SmartArt renderer flag; see `PptxViewerOptions.smartArt3D`. */
	smartArt3D?: boolean;
	/**
	 * Opt-in interactive WebGL surface-chart renderer flag; see
	 * `PptxViewerOptions.surfaceChart3D`.
	 */
	surfaceChart3D?: boolean;
	/**
	 * Opt-in interactive WebGL bar3D-chart renderer flag; see
	 * `PptxViewerOptions.barChart3D`.
	 */
	barChart3D?: boolean;
	/**
	 * Opt-in interactive WebGL line3D-chart renderer flag; see
	 * `PptxViewerOptions.lineChart3D`.
	 */
	lineChart3D?: boolean;
	/**
	 * Opt-in interactive WebGL area3D-chart renderer flag; see
	 * `PptxViewerOptions.areaChart3D`.
	 */
	areaChart3D?: boolean;
	/**
	 * Opt-in interactive WebGL pie3D-chart renderer flag; see
	 * `PptxViewerOptions.pieChart3D`.
	 */
	pieChart3D?: boolean;
	/** True only for the live presentation stage; see `ElementRenderContext.presenting`. */
	presenting?: boolean;
	/** The deck's Show Media Controls; see `ElementRenderContext.showMediaControls`. */
	showMediaControls?: boolean;
	/** The deck's Play Narrations; see `ElementRenderContext.playNarrations`. */
	playNarrations?: boolean;
	/** Full deck and active index used by presentation Zoom elements. */
	slides?: readonly PptxSlide[];
	currentSlideIndex?: number;
	onZoomClick?: (target: ZoomNavigationTarget, returnSlideIndex: number) => void;
	onSmartArtNodeTextChange?: (element: PptxElement, nodeId: string, text: string) => void;
	onSmartArtNodeFillChange?: (element: PptxElement, nodeId: string, fill: string) => void;
	/** See `ElementRenderContext.onChartPointChange`. */
	readonly onChartPointChange?: (element: PptxElement, chartData: PptxChartData) => void;
	/** See `ElementRenderContext.onTableResizeColumns`. */
	readonly onTableResizeColumns?: (element: PptxElement, widths: number[]) => void;
	/** See `ElementRenderContext.onTableResizeRow`. */
	readonly onTableResizeRow?: (element: PptxElement, rowIndex: number, height: number) => void;
	/** See `ElementRenderContext.chartPartSelection`. */
	readonly chartPartSelection?: ChartPartSelection | null;
	/** See `ElementRenderContext.onChartPartSelect`. */
	readonly onChartPartSelect?: (element: PptxElement, part: ChartPartRef) => void;
	/** See `ElementRenderContext.selectedElementIds`. */
	readonly selectedElementIds?: ReadonlySet<string>;
	/**
	 * True only for the main (interactive) canvas, never the thumbnail rail.
	 * Marks every rendered element (recursively, including group children) with
	 * `data-pptx-element="true"` and the stage itself with
	 * `role="region" aria-roledescription="slide"` - the framework-neutral e2e
	 * test hooks the React/Vue/Angular bindings also emit. Defaults to `false`.
	 */
	interactive?: boolean;
	/**
	 * Keep the `data-element-id` marker on every rendered element. Defaults to
	 * `true`. Pass `false` for a static stage (thumbnails, previews, sorter
	 * tiles), whose copies would otherwise shadow the editing canvas in
	 * `[data-element-id]` queries; `stageKeepsElementIds` decides it from the
	 * stage's role. The markers are removed once the stage is assembled.
	 */
	exposeElementIds?: boolean;
	/** Whether inherited layout/master nodes participate in editing. */
	templateEditing?: boolean;
	/** Per-element native-animation playback state (presentation mode only). */
	presentationStates?: ReadonlyMap<string, ElementAnimationState>;
	/**
	 * Invoked with the built render context once the stage is assembled. Lets the
	 * presentation playback re-render single elements (staged chart / SmartArt
	 * build, `p:animClr` fill / stroke) in place without rebuilding the stage.
	 */
	captureContext?: (context: ElementRenderContext) => void;
	/**
	 * Reports an element omitted because its renderer threw (`console.error` when absent). The
	 * failed element renders nothing; its neighbours and the stage still render.
	 */
	onElementRenderError?: ElementRenderErrorHandler;
	/**
	 * Failures remembered across rebuilds of the same surface, so an unchanged failed element is
	 * neither retried nor reported again on every repaint (`createElementRenderFailures`).
	 */
	elementRenderFailures?: ElementRenderFailures;
}

/**
 * Render one slide as a fixed-size stage: the resolved slide background plus
 * every element dispatched through the registry, scaled with a CSS transform
 * (`transform-origin: top left`), exactly like the other bindings' stages.
 *
 * The returned node is `canvasSize * scale` ON SCREEN but laid out at the
 * unscaled canvas size, so the caller should wrap it in a box sized to
 * `canvasSize * scale` (the viewer's stage host and thumbnails both do).
 */
export function renderSlideStage(options: SlideStageOptions): HTMLElement {
	const { document: doc, canvasSize, mediaDataUrls, registry, t } = options;
	const allowed = options.linkedContent === true;
	const slide = linkedContentView(options.slide, allowed);
	const model = modelElementLookup(options.slide, allowed || slide === options.slide);
	const scale = options.scale ?? 1;
	const interactive = options.interactive ?? false;

	const stage = createEl(doc, 'div', 'pptxv-stage', {
		width: `${canvasSize.width}px`,
		height: `${canvasSize.height}px`,
		transform: `scale(${scale})`,
		transformOrigin: 'top left',
		position: 'relative',
		overflow: 'hidden',
		// Motion-path keyframes translate by a fraction of the SLIDE (a CSS
		// `translate(%)` would resolve against the ELEMENT box instead and make a
		// small shape barely move), so every stage publishes its own size for
		// those `calc()` offsets. Set here rather than at the call sites so the
		// editing stage and the presentation stage can never disagree.
		'--pptx-slide-w': `${canvasSize.width}px`,
		'--pptx-slide-h': `${canvasSize.height}px`,
		'--pptxv-grid-size': `${options.gridSpacingPx ?? 10}px`,
		// One device pixel in slide px: thin strokes stay visible on screen.
		...deviceStrokeStageStyle(scale),
		...getSlideBackgroundStyle(slide, { widthPx: canvasSize.width, heightPx: canvasSize.height }),
	});
	if (interactive || options.reading) {
		stage.setAttribute('role', 'region');
		stage.setAttribute('aria-roledescription', 'slide');
		stage.setAttribute('aria-label', t('pptx.canvas.slide'));
	}
	let renderedNodes: Element[] | undefined = [];
	const hasZoomElement = (elements: readonly PptxElement[]): boolean => {
		for (let i = 0; i < elements.length; i++) {
			const el = elements[i]!;
			if (el.type === 'zoom') return true;
			if (el.type === 'group' && hasZoomElement(el.children)) return true;
		}
		return false;
	};
	const context: ElementRenderContext = {
		reading: options.reading,
		document: doc,
		slide,
		slides:
			options.slides && (allowed || hasZoomElement(slide.elements))
				? linkedContentView(options.slides, allowed)
				: options.slides,
		currentSlideIndex: options.currentSlideIndex,
		onZoomClick: options.onZoomClick,
		canvasSize,
		scale,
		mediaDataUrls,
		colorScheme: options.colorScheme,
		fontScheme: options.fontScheme,
		formatScheme: options.formatScheme,
		tableStyleMap: options.tableStyleMap && linkedContentView(options.tableStyleMap, allowed),
		fieldContext: options.fieldContext,
		findHighlights: options.findHighlights,
		presentationStates: options.presentationStates,
		t,
		smartArt3D: options.smartArt3D ?? false,
		surfaceChart3D: options.surfaceChart3D ?? false,
		barChart3D: options.barChart3D ?? false,
		lineChart3D: options.lineChart3D ?? false,
		areaChart3D: options.areaChart3D ?? false,
		pieChart3D: options.pieChart3D ?? false,
		presenting: options.presenting ?? false,
		showMediaControls: options.showMediaControls,
		playNarrations: options.playNarrations,
		interactive,
		onSmartArtNodeTextChange: modelCallback(options.onSmartArtNodeTextChange, model),
		onSmartArtNodeFillChange: modelCallback(options.onSmartArtNodeFillChange, model),
		onChartPointChange: modelCallback(options.onChartPointChange, model),
		onTableResizeColumns: modelCallback(options.onTableResizeColumns, model),
		onTableResizeRow: modelCallback(options.onTableResizeRow, model),
		chartPartSelection: options.chartPartSelection,
		onChartPartSelect: modelCallback(options.onChartPartSelect, model),
		selectedElementIds: options.selectedElementIds,
		edgeBleeds: resolveStageEdgeBleeds(undefined, slide, options.selectedElementIds),
		registry,
		renderElement(element: PptxElement, zIndex: number) {
			// Hidden via the Selection Pane: build no node at all, exactly as
			// PowerPoint draws nothing for it. This is the ONE choke point every
			// surface goes through (canvas, group children, thumbnails, the master
			// rail and the offscreen export raster), so the rule lands everywhere
			// from here. Returning `null` is already the contract for "nothing to
			// render", and both the stage loop and the group renderer skip it.
			if (!isElementRendered(element)) {
				return null;
			}
			// One element's failure omits only that element (group children included): the
			// stage, its neighbours and the canvas stay.
			const before = renderedNodes?.length ?? 0;
			const node = guardElementRender(
				element,
				() => registry.resolve(element.type)(element, zIndex, context),
				{
					slideId: slide.id,
					onElementRenderError: options.onElementRenderError,
					failures: options.elementRenderFailures,
					onFailure: () => {
						for (const orphan of renderedNodes?.splice(before) ?? []) {
							disposePptxRenderStage(orphan);
						}
					},
				},
			);
			if (node) renderedNodes?.push(node);
			if (node && interactive && 'setAttribute' in node) {
				// The element marker means "rendered slide element carrying the
				// contract", not "editable right now": an interaction-locked template
				// (master/layout) element keeps it, matching the other bindings, and
				// only loses pointer interactivity.
				const templateLocked = isTemplateElementId(element.id) && !options.templateEditing;
				if (templateLocked) {
					node.style.pointerEvents = 'none';
				}
				node.setAttribute('data-pptx-element', 'true');
			}
			// Interaction-only hit-target overlay for a degenerate
			// (sub-MIN_ELEMENT_SIZE) element of ANY type (issue #285 follow-up):
			// this choke point is the one place every element, of every type,
			// passes through (including group children, recursively), so it is
			// the single wiring point for every type EXCEPT the two that already
			// carry their own copy of this affordance: `text`/`shape`
			// (`renderTextShapeElement`, whose overlay sits INSIDE the fill/stroke
			// box rather than appended after the fact) and `connector` (its own,
			// unrelated `connectorHitStrokeWidth` mechanism widens the stroke
			// itself, which already makes a hairline connector grabbable).
			if (
				node &&
				element.type !== 'text' &&
				element.type !== 'shape' &&
				element.type !== 'connector' &&
				shouldRenderHitTarget(interactive, options.presenting ?? false)
			) {
				const hitTargetStyle = elementHitTargetStyle(element);
				if (hitTargetStyle) {
					const hitTarget = createEl(doc, 'div', undefined, hitTargetStyle);
					hitTarget.setAttribute('aria-hidden', 'true');
					hitTarget.setAttribute('data-pptx-hit-target', 'true');
					node.appendChild(hitTarget);
				}
			}
			return node;
		},
	};

	try {
		options.captureContext?.(context);

		slide.elements.forEach((element, index) => {
			const node = context.renderElement(element, index);
			if (node) {
				stage.appendChild(node);
			}
		});

		// Give every interactive rendered element the same shared role/label/
		// decorative model the other four bindings apply at their own stage
		// boundary. This used to be a hand-rolled subset with no "Mark as
		// decorative" (G16) handling at all, so a decorative picture (or any other
		// decorative element) stayed announced to assistive tech in this binding
		// alone; it also stays at the stage boundary (rather than per-renderer) so
		// custom host renderers receive it too, and thumbnails do not duplicate the
		// slide's screen-reader tree.
		if (interactive || options.reading) {
			applyRenderedElementAccessibility(stage, slide.elements, {
				presenting: options.presenting ?? false,
			});
		}

		// Authoring chrome for an Action Setting (amber "has action" badge + hover
		// link tooltip). Applied here, once the stage is assembled, rather than
		// inside each element renderer: the registry hands every type its own root
		// node, so a per-renderer copy would be a dozen duplicates of the same
		// markup. An inherited master/layout shape only gets it while template
		// editing is on, matching the interaction gate above.
		if (interactive) {
			applyElementActionAffordances(
				stage,
				slide.elements.filter(
					(element) => options.templateEditing || !isTemplateElementId(element.id),
				),
				{
					canInteract: true,
					presenting: options.presenting ?? false,
					labels: actionAffordanceLabels((key) => t(key)),
				},
			);
		}

		// ActiveX controls (`p:controls > p:control`) cannot run inside a viewer.
		// Draw each one's static fallback picture when core resolved one, otherwise
		// a labelled placeholder badge, so the slide shows where the control lives
		// instead of a blank gap (React-only before this; the other bindings drew
		// nothing).
		if (slide.activeXControls && slide.activeXControls.length > 0) {
			stage.appendChild(buildActiveXControlsOverlay(doc, slide.activeXControls, canvasSize));
		}

		// After assembly: the group renderer indexes its own subtree by these ids.
		if (options.exposeElementIds === false) {
			stripElementIdMarkers(stage);
		}

		return stage;
	} catch (error) {
		// A nested group may fail before its already-rendered charts reach stage.
		for (const node of renderedNodes ?? []) disposePptxRenderStage(node);
		disposePptxRenderStage(stage);
		throw error;
	} finally {
		// The captured context also renders later animation frames. Retain nodes
		// only during construction, otherwise every replaced frame stays alive.
		renderedNodes = undefined;
	}
}

type ElementCallback<A extends unknown[]> = (element: PptxElement, ...args: A) => void;

/**
 * The model's own element for an element the stage drew through the linked-content gate, by
 * id, group children included. Identity when nothing was withheld.
 */
function modelElementLookup(
	slide: PptxSlide,
	unchanged: boolean,
): (element: PptxElement) => PptxElement {
	if (unchanged) {
		return (element) => element;
	}
	const byId = new Map<string, PptxElement>();
	const index = (elements: readonly PptxElement[]): void => {
		for (const element of elements) {
			byId.set(element.id, element);
			if (element.type === 'group') {
				index(element.children);
			}
		}
	};
	index(slide.elements);
	return (element) => byId.get(element.id) ?? element;
}

/**
 * A host callback that edits from the element it receives: hand it the model's element, so an
 * edit made while linked content is withheld keeps the deck's links.
 */
function modelCallback<A extends unknown[]>(
	callback: ElementCallback<A> | undefined,
	model: (element: PptxElement) => PptxElement,
): ElementCallback<A> | undefined {
	return callback && ((element, ...args) => callback(model(element), ...args));
}

/**
 * Retire raw-DOM render subscriptions before removing/replacing a stage or host.
 * Idempotent; does not remove DOM, clear other viewers' caches or revoke URLs.
 */
export function disposePptxRenderStage(stage: Element): void {
	disposeChartPixelSubscriptions(stage);
	disposeMediaControlBars(stage);
}
