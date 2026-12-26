/**
 * inspector-panel.component.ts: Editor inspector panel for the PPTX viewer.
 *
 * Selector: `pptx-inspector-panel`
 *
 * Renders a compact property panel for the single selected element.
 * All value-extraction and patch-building is delegated to inspector-helpers.ts.
 *
 * Usage:
 * ```html
 * <pptx-inspector-panel
 *   [element]="selectedElement"
 *   [slideIndex]="activeSlideIndex()"
 * />
 * ```
 */

import {
	ChangeDetectionStrategy,
	Component,
	CUSTOM_ELEMENTS_SCHEMA,
	computed,
	inject,
	input,
	linkedSignal,
} from '@angular/core';
import { LucideArrowDown, LucideArrowUp } from '@lucide/angular';
import { TranslatePipe, TranslateService } from '@ngx-translate/core';
import type {
	ElementGeometryPatch,
	LiveColorInput,
	ThemeColorPickerCommit,
	ZoomCoverPatchEvent,
} from 'ooxml-ui/pptx';
import {
	applyTableStyleDelete,
	applyTableStyleMapChange,
	createLiveColorInput,
	deferWhileComposing,
	sizePositionSections,
	elementLockTogglePatch,
	elementAtLiveSelection,
	formatEditPatch,
	formatLiveText,
	liveTextFormatPatch,
	formatSelectionElements,
	planFormatFanOut,
	handleLiveColorEvent,
	isElementLocked,
	rebuildDrawingShapesIfCleared,
	resolvePalette,
	shapeFillChange,
	textFontSizePtToPx,
} from 'ooxml-ui/pptx';
import {
	TABLE_TEXT_SECTIONS,
	tableParagraphPatch,
	tableParagraphSections,
	tableParagraphTarget,
} from 'ooxml-ui/pptx/render/inspector/table-text-fields';
import type {
	ChartPptxElement,
	MediaPptxElement,
	ParsedTableStyleMap,
	PptxAnimationTimelineAnchor,
	PptxElement,
	PptxElementAnimation,
	PptxSmartArtData,
	PptxThemeColorRef,
	ShapeStyle,
	SmartArtPptxElement,
	TablePptxElement,
	TextStyle,
} from 'pptx-viewer-core';
import { hasShapeProperties, hasTextProperties } from 'pptx-viewer-core';

import { AccessibilityTextPanelComponent } from './accessibility-text-panel.component';
import { ActionSettingsPanelComponent } from './action-settings-panel.component';
import { AnimationAuthorPanelComponent } from './animation-author-panel.component';
import { ChartDataEditorComponent } from './chart-data-editor.component';
import { ChartTypeSelectorComponent } from './chart-type-selector.component';
import { EditorStateService } from './editor-state.service';
import { EffectsPanelComponent } from './effects-panel.component';
import { ElementFlipControlsComponent } from './element-flip-controls.component';
import { ElementMiscPropertiesComponent } from './element-misc-properties.component';
import {
	FormatSectionsComponent,
	FormatSectionTemplateDirective,
} from './format-sections.component';
import { ImagePropertiesPanelComponent } from './image-properties-panel.component';
import { InspectorFieldsComponent } from './inspector-fields.component';
import {
	fillColorOf,
	fontSizeOf,
	isBold,
	isItalic,
	isUnderline,
	strokeColorOf,
	textColorAtHeldSelection,
	textColorOf,
} from './inspector-helpers';
import { IsMobileService } from './is-mobile';
import { LineFormatPanelComponent } from './line-format-panel.component';
import { FormatSelectionService, injectLiveCharacterStyle } from './live-paragraph-style';
import { LoadContentService } from './load-content.service';
import { MediaPropertiesPanelComponent } from './media-properties-panel.component';
import { injectMixedControls, MixedControlDirective } from './mixed-control.directive';
import { RecentColorsRowComponent } from './recent-colors-row.component';
import { RecentColorsService } from './recent-colors.service';
import { tableFontCells } from './ribbon-font-table';
import { ShapeAuthoringPanelComponent } from './shape-authoring-panel.component';
import { ShapeFillSectionComponent } from './shape-fill-section.component';
import { SmartArtLayoutSwitchService } from './smart-art-layout-switch.service';
import { SmartArtPropertiesComponent } from './smart-art-properties.component';
import { TableCellFormattingComponent } from './table-cell-formatting.component';
import { TableDataEditorComponent } from './table-data-editor.component';
import { TablePropertiesComponent } from './table-properties.component';
import { TableSelectionService } from './table-selection.service';
import { Text3DPanelComponent } from './text-3d-panel.component';
import { TextAdvancedPanelComponent } from './text-advanced-panel.component';
import { TextEffectsPanelComponent } from './text-effects-panel.component';
import { TextWarpGalleryComponent } from './text-warp-gallery.component';
import { ThemeColorSwatchGridComponent } from './theme-color-swatch-grid.component';
import { ViewerCanvasEditingService } from './viewer-canvas-editing.service';
import { ViewerInspectorPanelService } from './viewer-inspector-panel.service';

@Component({
	selector: 'pptx-inspector-panel',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	imports: [
		AccessibilityTextPanelComponent,
		EffectsPanelComponent,
		LineFormatPanelComponent,
		ShapeFillSectionComponent,
		TextAdvancedPanelComponent,
		TableDataEditorComponent,
		TablePropertiesComponent,
		TableCellFormattingComponent,
		ChartDataEditorComponent,
		ChartTypeSelectorComponent,
		SmartArtPropertiesComponent,
		AnimationAuthorPanelComponent,
		ActionSettingsPanelComponent,
		ImagePropertiesPanelComponent,
		MediaPropertiesPanelComponent,
		MixedControlDirective,
		ElementMiscPropertiesComponent,
		ElementFlipControlsComponent,
		FormatSectionsComponent,
		FormatSectionTemplateDirective,
		InspectorFieldsComponent,
		ShapeAuthoringPanelComponent,
		Text3DPanelComponent,
		TextEffectsPanelComponent,
		TextWarpGalleryComponent,
		RecentColorsRowComponent,
		ThemeColorSwatchGridComponent,
		TranslatePipe,
		LucideArrowUp,
		LucideArrowDown,
	],
	providers: [IsMobileService, FormatSelectionService],
	template: `
		<!--
			NOTE (mobile-safe inputs): every numeric / colour input is keyed on the
			selected element's id via @if blocks. Angular destroys and recreates the
			<input> only when a *different* element is selected, seeding its initial
			value once. While the user types, the [value] binding is NOT re-evaluated
			against the live (just-patched) element, so .value is never rewritten
			mid-edit: the caret stays put and the on-screen keyboard does not dismiss.
			All commits happen on (change) (blur), reading event.target.value. The
			native colour pickers also preview on (input): every shade of a drag
			shows on the slide without an undo step, and the drag becomes ONE undo
			step and one recent colour when it settles (shared createLiveColorInput).
		-->
		<aside [class]="inspectorClass()" [attr.aria-label]="'pptx.inspector.properties' | translate">
			<pptx-format-sections [elements]="formatElements()" (patch)="onPatch($event)">
				<ng-template pptxFormatSection="font">
					@if (el().type === 'table') {
						<pptx-inspector-fields
							[sections]="tableText.font"
							[read]="sameTable"
							[target]="el()"
							[targetKey]="el().id"
							[disabled]="!canEdit()"
							(patch)="onPatch($event)"
						/>
					}
					<!-- ── Text style (text-bearing elements only) ─────────────────────── -->
					@if (hasText()) {
						<section class="pptx-ng-inspector__section">
							<h3 class="pptx-ng-inspector__heading">{{ 'pptx.inspector.text' | translate }}</h3>

							@if (elementKey(); as key) {
								<div class="pptx-ng-inspector__row" [attr.data-el-key]="key">
									<label class="pptx-ng-inspector__label" for="insp-text-color">{{
										'pptx.inspector.color' | translate
									}}</label>
									<input
										id="insp-text-color"
										class="pptx-ng-inspector__color"
										type="color"
										pptxMixed="textColor"
										[value]="characterSeed().textColor"
										(input)="onLiveColor(textColorInput, $event)"
										(change)="onLiveColor(textColorInput, $event)"
										(blur)="onLiveColor(textColorInput, $event)"
									/>
									<label class="pptx-ng-inspector__label" for="insp-font-size">{{
										'pptx.inspector.size' | translate
									}}</label>
									<input
										id="insp-font-size"
										class="pptx-ng-inspector__input pptx-ng-inspector__input--number"
										type="number"
										inputmode="decimal"
										min="1"
										step="any"
										pptxMixed="textSize"
										[value]="mixed('textSize') ? '' : characterSeed().fontSize"
										(change)="onFontSizeChange($event)"
									/>
								</div>
								<pptx-theme-color-swatch-grid
									[selectedRef]="mixed('textColor') ? undefined : textColorRef()"
									[selectedHex]="mixed('textColor') ? undefined : liveTextColor()"
									(pick)="onTextThemeColor($event)"
								/>
								<pptx-recent-colors-row
									[colors]="recentColors.recent()"
									(pick)="onTextColorPick($event)"
								/>
							}

							<div class="pptx-ng-inspector__row pptx-ng-inspector__row--toggles">
								<button
									type="button"
									class="pptx-ng-inspector__toggle"
									data-pptx-compact
									[class.is-active]="currentBold() && !mixed('bold')"
									[class.is-mixed]="mixed('bold')"
									[attr.aria-pressed]="mixed('bold') ? 'mixed' : currentBold()"
									[attr.title]="mixed('bold') ? ('pptx.formatPane.mixed' | translate) : null"
									[attr.aria-label]="'pptx.inspector.bold' | translate"
									(click)="onBoldToggle()"
								>
									<strong>B</strong>
								</button>
								<button
									type="button"
									class="pptx-ng-inspector__toggle"
									data-pptx-compact
									[class.is-active]="currentItalic() && !mixed('italic')"
									[class.is-mixed]="mixed('italic')"
									[attr.aria-pressed]="mixed('italic') ? 'mixed' : currentItalic()"
									[attr.title]="mixed('italic') ? ('pptx.formatPane.mixed' | translate) : null"
									[attr.aria-label]="'pptx.inspector.italic' | translate"
									(click)="onItalicToggle()"
								>
									<em>I</em>
								</button>
								<button
									type="button"
									class="pptx-ng-inspector__toggle"
									data-pptx-compact
									[class.is-active]="currentUnderline() && !mixed('underline')"
									[class.is-mixed]="mixed('underline')"
									[attr.aria-pressed]="mixed('underline') ? 'mixed' : currentUnderline()"
									[attr.title]="mixed('underline') ? ('pptx.formatPane.mixed' | translate) : null"
									[attr.aria-label]="'pptx.inspector.underline' | translate"
									(click)="onUnderlineToggle()"
								>
									<span style="text-decoration:underline">U</span>
								</button>
							</div>
						</section>
					}

					@if (el().type !== 'table') {
						<pptx-text-warp-gallery [element]="el()" (patch)="onPatch($event)" />
						<pptx-text-effects-panel [element]="characterElement()" (patch)="onPatch($event)" />
						<pptx-text-3d-panel [element]="characterElement()" (patch)="onPatch($event)" />
					}
				</ng-template>
				<ng-template pptxFormatSection="paragraph">
					@if (el().type === 'table') {
						<pptx-inspector-fields
							[sections]="tableText.paragraph"
							[read]="sameTable"
							[target]="el()"
							[targetKey]="el().id"
							[disabled]="!canEdit()"
							(patch)="onPatch($event)"
						/>
						<pptx-inspector-fields
							[sections]="tableParagraphFields()"
							[read]="tableParagraphOf"
							[target]="tableParagraph()"
							[targetKey]="el().id"
							[disabled]="!canEdit()"
							(patch)="onTableParagraph($event)"
						/>
					}
					@if (el().type !== 'table') {
						<pptx-text-advanced-panel [element]="el()" (patch)="onPatch($event)" />
					}
				</ng-template>
				<ng-template pptxFormatSection="picture">
					@if (imageEl(); as image) {
						<pptx-image-properties-panel
							[element]="image"
							[canEdit]="canEdit()"
							(patch)="onPatch($event)"
						/>
					}
				</ng-template>
				<ng-template pptxFormatSection="table">
					<!-- ── Table data editor ──────────────────────────────────────────── -->
					@if (tableEl(); as t) {
						<!-- Open by default, as the other four bindings show these two sections. -->
						<details class="pptx-ng-inspector__details" open>
							<summary class="pptx-ng-inspector__summary">
								{{ 'pptx.inspector.tableData' | translate }}
							</summary>
							<pptx-table-data-editor [element]="t" (elementChange)="onElementReplace($event)" />
						</details>

						<!-- ── Table style (structure, presets, widths, heights) ─────────── -->
						<details class="pptx-ng-inspector__details" open>
							<summary class="pptx-ng-inspector__summary">
								{{ 'pptx.inspector.tableStyle' | translate }}
							</summary>
							<pptx-table-properties
								[element]="t"
								[tableStyleMap]="loader?.tableStyleMap()"
								(elementChange)="onElementReplace($event)"
								(tableStyleMapChange)="onTableStyleMapChange($event)"
								(deleteTableStyle)="onDeleteTableStyle($event)"
							/>
						</details>

						<!-- ── Selected cell formatting ─────────────────────────────────── -->
						<details class="pptx-ng-inspector__details" open>
							<summary class="pptx-ng-inspector__summary">
								{{ 'pptx.inspector.cellFormatting' | translate }}
							</summary>
							<pptx-table-cell-formatting
								[element]="t"
								(elementChange)="onElementReplace($event)"
							/>
						</details>
					}
				</ng-template>
				<ng-template pptxFormatSection="chart">
					<!-- ── Chart type / title / grouping ────────────────────────────── -->
					@if (chartEl(); as c) {
						<details class="pptx-ng-inspector__details" open>
							<summary class="pptx-ng-inspector__summary">
								{{ 'pptx.chart.heading' | translate }}
							</summary>
							<pptx-chart-type-selector
								[element]="c"
								[canEdit]="canEdit()"
								(elementChange)="onElementReplace($event)"
							/>
						</details>
					}

					<!-- ── Chart data editor ──────────────────────────────────────────── -->
					@if (chartEl(); as c) {
						<details class="pptx-ng-inspector__details" open>
							<summary class="pptx-ng-inspector__summary">
								{{ 'pptx.inspector.chartData' | translate }}
							</summary>
							<pptx-chart-data-editor [element]="c" (elementChange)="onElementReplace($event)" />
						</details>
					}
				</ng-template>
				<ng-template pptxFormatSection="smartArt">
					<!-- ── SmartArt editing ───────────────────────────────────────────── -->
					@if (smartArtData(); as sa) {
						<section class="pptx-ng-inspector__section">
							<pptx-smart-art-properties
								[smartArtData]="sa"
								(smartArtDataChange)="onSmartArtDataChange($event)"
								(layoutPick)="layoutSwitch?.switchTo(el().id, $event)"
							/>
						</section>
					}
				</ng-template>
				<ng-template pptxFormatSection="media">
					@if (mediaEl(); as media) {
						<pptx-media-properties-panel [element]="media" (patch)="onPatch($event)" />
					}
				</ng-template>
				<ng-template pptxFormatSection="object">
					<pptx-element-misc-properties
						[element]="el()"
						[canEdit]="canEdit()"
						part="ole"
						(patch)="onPatch($event)"
					/>
				</ng-template>
				<ng-template pptxFormatSection="fill">
					<section class="pptx-ng-inspector__section" data-pptx-inspector-section="fill-stroke">
						<pptx-shape-fill-section [element]="el()" (patch)="onPatch($event)">
							@if (elementKey(); as key) {
								<div class="pptx-ng-inspector__row" [attr.data-el-key]="key">
									<label class="pptx-ng-inspector__label" for="insp-fill">{{
										'pptx.inspector.fill' | translate
									}}</label>
									<input
										id="insp-fill"
										class="pptx-ng-inspector__color"
										type="color"
										pptxMixed="fillColor"
										[value]="seed().fillColor"
										(input)="onLiveColor(fillColorInput, $event)"
										(change)="onLiveColor(fillColorInput, $event)"
										(blur)="onLiveColor(fillColorInput, $event)"
									/>
								</div>
								<div class="pptx-ng-inspector__row" [attr.data-el-key]="key">
									<span class="pptx-ng-inspector__label">{{
										'pptx.inspector.fill' | translate
									}}</span>
									<pptx-theme-color-swatch-grid
										[selectedRef]="mixed('fillColor') ? undefined : fillColorRef()"
										[selectedHex]="mixed('fillColor') ? undefined : liveFillColor()"
										(pick)="onFillThemeColor($event)"
									/>
								</div>
								<pptx-recent-colors-row
									[colors]="recentColors.recent()"
									(pick)="onFillColorPick($event)"
								/>
							}
						</pptx-shape-fill-section>
					</section>
				</ng-template>
				<ng-template pptxFormatSection="outline" let-view>
					<section class="pptx-ng-inspector__section">
						@if (elementKey(); as key) {
							<div class="pptx-ng-inspector__row" [attr.data-el-key]="key">
								<label class="pptx-ng-inspector__label" for="insp-stroke">{{
									'pptx.inspector.stroke' | translate
								}}</label>
								<input
									id="insp-stroke"
									class="pptx-ng-inspector__color"
									type="color"
									pptxMixed="strokeColor"
									[value]="seed().strokeColor"
									(input)="onLiveColor(strokeColorInput, $event)"
									(change)="onLiveColor(strokeColorInput, $event)"
									(blur)="onLiveColor(strokeColorInput, $event)"
								/>
							</div>
							<div class="pptx-ng-inspector__row" [attr.data-el-key]="key">
								<span class="pptx-ng-inspector__label">{{
									'pptx.inspector.stroke' | translate
								}}</span>
								<pptx-theme-color-swatch-grid
									[selectedRef]="mixed('strokeColor') ? undefined : strokeColorRef()"
									[selectedHex]="mixed('strokeColor') ? undefined : liveStrokeColor()"
									(pick)="onStrokeThemeColor($event)"
								/>
							</div>
							<pptx-recent-colors-row
								[colors]="recentColors.recent()"
								(pick)="onStrokeColorPick($event)"
							/>
						}
						<pptx-line-format-panel [element]="el()" (patch)="onPatch($event)" />
					</section>
					@if (view.arrowheads) {
						<pptx-element-misc-properties
							[element]="el()"
							part="connector"
							(patch)="onPatch($event)"
						/>
					}
				</ng-template>
				<ng-template pptxFormatSection="effects">
					<pptx-effects-panel
						[element]="el()"
						[lookup]="elementLookup"
						(patch)="onPatch($event)"
						(preview)="onEffectPreview($event)"
					/>
				</ng-template>
				<ng-template pptxFormatSection="arrange">
					<pptx-element-flip-controls [element]="el()" (patch)="onPatch($event)" />
					<pptx-shape-authoring-panel [element]="el()" (patch)="onPatch($event)" />
					<pptx-element-misc-properties
						[element]="el()"
						[canEdit]="canEdit()"
						part="group"
						(patch)="onPatch($event)"
					/>
					<!-- ── Arrange ────────────────────────────────────────────────────── -->
					<section class="pptx-ng-inspector__section">
						<div
							class="pptx-ng-inspector__row"
							style="justify-content:space-between;margin-bottom:0.35rem"
						>
							<h3 class="pptx-ng-inspector__heading" style="margin:0">
								{{ 'pptx.editorToolbar.arrange' | translate }}
							</h3>
							<button
								type="button"
								class="pptx-ng-inspector__btn"
								style="flex:0 0 auto;padding:2px 6px"
								[attr.aria-pressed]="isLocked()"
								[title]="(isLocked() ? 'pptx.inspector.unlock' : 'pptx.inspector.lock') | translate"
								(click)="onLockToggle()"
							>
								{{ (isLocked() ? 'pptx.inspector.locked' : 'pptx.inspector.lock') | translate }}
							</button>
						</div>

						<div class="pptx-ng-inspector__row">
							<button
								type="button"
								class="pptx-ng-inspector__btn"
								[title]="'pptx.contextMenu.bringToFront' | translate"
								(click)="editor.bringSelectedToFront(slideIndex())"
							>
								{{ 'pptx.arrange.front' | translate }}
							</button>
							<button
								type="button"
								class="pptx-ng-inspector__btn"
								[title]="'pptx.contextMenu.sendToBack' | translate"
								(click)="editor.sendSelectedToBack(slideIndex())"
							>
								{{ 'pptx.arrange.back' | translate }}
							</button>
							<button
								type="button"
								class="pptx-ng-inspector__btn"
								[title]="'pptx.contextMenu.bringForward' | translate"
								(click)="editor.bringSelectedForward(slideIndex())"
							>
								<svg lucideArrowUp class="h-3.5 w-3.5"></svg>
							</button>
							<button
								type="button"
								class="pptx-ng-inspector__btn"
								[title]="'pptx.contextMenu.sendBackward' | translate"
								(click)="editor.sendSelectedBackward(slideIndex())"
							>
								<svg lucideArrowDown class="h-3.5 w-3.5"></svg>
							</button>
						</div>
					</section>
				</ng-template>
				<ng-template pptxFormatSection="sizePosition">
					<section class="pptx-ng-inspector__section" data-pptx-inspector-section="transform">
						@if (elementKey(); as key) {
							<!-- X / Y / W / H / rotation: the shared Size & Position descriptors. -->
							<pptx-inspector-fields
								[attr.data-el-key]="key"
								[sections]="geometrySections()"
								[read]="sameElement"
								[target]="el()"
								(patch)="onGeometryPatch($event)"
							/>
							@if (el().type === 'zoom') {
								<pptx-ui-zoom-cover
									[state]="zoomCoverState()"
									(zoom-cover-patch)="onZoomCoverPatch($event)"
								/>
							}
							<div class="pptx-ng-inspector__row pptx-ng-inspector__row--pairs">
								<label class="pptx-ng-inspector__label" for="insp-opacity">{{
									'pptx.inspector.opacity' | translate
								}}</label>
								<input
									id="insp-opacity"
									class="pptx-ng-inspector__input pptx-ng-inspector__input--number"
									type="number"
									inputmode="decimal"
									min="0"
									max="1"
									step="0.01"
									[value]="seed().opacity"
									(change)="onOpacityChange($event)"
								/>
							</div>
						}
					</section>
				</ng-template>
				<ng-template pptxFormatSection="altText">
					@if (accessibilityTextEl(); as a11yEl) {
						<pptx-accessibility-text-panel
							[element]="a11yEl"
							[canEdit]="canEdit()"
							(patch)="onPatch($event)"
						/>
					}
				</ng-template>
				<ng-template pptxFormatSection="action">
					<pptx-action-settings-panel
						[element]="el()"
						[slideCount]="editor.slides().length"
						(patch)="onPatch($event)"
					/>
				</ng-template>
			</pptx-format-sections>

			<!-- ── Animation authoring ────────────────────────────────────────── -->
			<details
				class="pptx-ng-inspector__details"
				[open]="animationSectionOpen()"
				(toggle)="onAnimationSectionToggle($event)"
			>
				<summary class="pptx-ng-inspector__summary">
					{{ 'pptx.inspector.animation' | translate }}
				</summary>
				<pptx-animation-author-panel
					[element]="el()"
					[slideIndex]="slideIndex()"
					[animations]="slideAnimations()"
					[slideElements]="slideElements()"
					[animationTimelineAnchors]="slideAnimationTimelineAnchors()"
					[canEdit]="canEdit()"
					(animationsChange)="onAnimationsChange($event)"
				/>
			</details>

			<!-- ── Element actions ────────────────────────────────────────────── -->
			<section class="pptx-ng-inspector__section">
				<div class="pptx-ng-inspector__row">
					<button
						type="button"
						class="pptx-ng-inspector__btn"
						(click)="editor.duplicateSelected(slideIndex())"
					>
						{{ 'pptx.arrange.duplicate' | translate }}
					</button>
					<button
						type="button"
						class="pptx-ng-inspector__btn pptx-ng-inspector__btn--danger"
						(click)="editor.deleteSelected(slideIndex())"
					>
						{{ 'pptx.arrange.delete' | translate }}
					</button>
				</div>
			</section>
		</aside>
	`,
	styles: `
		/* Fill the 288px inspector host and never grow past it: as an inline
		   element with a min-width: 220px column inside, the panel took the
		   min-content width of its widest row (the chart data grid, the flip
		   buttons) and pushed every control 124px past the host's right edge,
		   where the host clipped them. */
		:host {
			display: block;
			min-width: 0;
			max-width: 100%;
		}

		.pptx-ng-inspector {
			display: flex;
			flex-direction: column;
			gap: 0;
			box-sizing: border-box;
			width: 100%;
			padding: 0.5rem;
			background: var(--pptx-inspector-bg, #1e1e1e);
			color: var(--pptx-inspector-fg, #e0e0e0);
			font-size: 12px;
			min-width: 0;
			overflow-y: auto;
		}

		.pptx-ng-inspector > * {
			min-width: 0;
		}

		.pptx-ng-inspector__section {
			padding: 0.5rem 0;
			border-bottom: 1px solid var(--pptx-inspector-border, #333);
		}

		.pptx-ng-inspector__section:last-child {
			border-bottom: none;
		}

		.pptx-ng-inspector__heading {
			font-size: 10px;
			font-weight: 600;
			text-transform: uppercase;
			letter-spacing: 0.05em;
			color: var(--pptx-inspector-muted, #888);
			margin: 0 0 0.35rem 0;
		}

		.pptx-ng-inspector__details {
			border-bottom: 1px solid var(--pptx-inspector-border, #333);
		}

		.pptx-ng-inspector__summary {
			padding: 0.5rem 0;
			font-size: 10px;
			font-weight: 600;
			text-transform: uppercase;
			letter-spacing: 0.05em;
			color: var(--pptx-inspector-muted, #888);
			cursor: pointer;
			-webkit-user-select: none;
			user-select: none;
		}

		.pptx-ng-inspector__row {
			display: flex;
			align-items: center;
			gap: 0.35rem;
			margin-bottom: 0.35rem;
		}

		.pptx-ng-inspector__row:last-child {
			margin-bottom: 0;
		}

		.pptx-ng-inspector__row--toggles {
			gap: 0.25rem;
		}

		.pptx-ng-inspector__label {
			font-size: 10px;
			color: var(--pptx-inspector-muted, #888);
			min-width: 32px;
			text-align: right;
			flex-shrink: 0;
		}

		.pptx-ng-inspector__input {
			background: var(--pptx-inspector-input-bg, #2d2d2d);
			border: 1px solid var(--pptx-inspector-border, #444);
			color: inherit;
			border-radius: 3px;
			padding: 2px 4px;
			font-size: 12px;
		}

		.pptx-ng-inspector__input--number {
			width: 62px;
			text-align: right;
		}

		.pptx-ng-inspector__color {
			width: 32px;
			height: 22px;
			border: 1px solid var(--pptx-inspector-border, #444);
			border-radius: 3px;
			padding: 1px;
			cursor: pointer;
			background: transparent;
			flex-shrink: 0;
		}

		.pptx-ng-inspector__toggle {
			width: 26px;
			height: 22px;
			background: var(--pptx-inspector-input-bg, #2d2d2d);
			border: 1px solid var(--pptx-inspector-border, #444);
			color: inherit;
			border-radius: 3px;
			cursor: pointer;
			display: flex;
			align-items: center;
			justify-content: center;
			font-size: 12px;
		}

		/*
		 * Touch / mobile: larger hit targets, full-width inputs, and a
		 * full-width box-sized panel so the inspector works as a bottom sheet
		 * even when used standalone (the orchestrator host adds the drawer
		 * positioning + backdrop + swipe-to-dismiss around it).
		 *
		 * Driven by the .is-mobile class (IsMobileService, the canonical 768px
		 * breakpoint) and mirrored by a media query as a no-JS fallback.
		 */
		.pptx-ng-inspector.is-mobile {
			width: 100%;
			min-width: 0;
			box-sizing: border-box;
			font-size: 14px;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__row {
			flex-wrap: wrap;
			gap: 0.5rem;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__label {
			min-width: 28px;
		}

		/*
		 * Two label + input pairs per row (X/Y, W/H, rotation/opacity): a wrapping flex row put
		 * the second label beside the first input and its input on the next line. A four-column
		 * grid keeps each label with its own input.
		 */
		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__row--pairs {
			display: grid;
			grid-template-columns: auto minmax(0, 1fr) auto minmax(0, 1fr);
			align-items: center;
			column-gap: 0.5rem;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__row--pairs .pptx-ng-inspector__input--number {
			min-width: 0;
			width: 100%;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__input {
			flex: 1 1 auto;
			min-height: 44px;
			font-size: 16px; /* prevents iOS auto-zoom on focus */
			padding: 6px 8px;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__input--number {
			width: auto;
			min-width: 72px;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__color {
			width: 44px;
			height: 44px;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__toggle {
			min-width: 44px;
			width: auto;
			flex: 1 1 auto;
			height: 44px;
			font-size: 15px;
		}

		.pptx-ng-inspector.is-mobile .pptx-ng-inspector__btn {
			min-width: 44px;
			min-height: 44px;
			padding: 8px 10px;
			font-size: 13px;
		}

		@media (pointer: coarse), (max-width: 767px) {
			.pptx-ng-inspector {
				width: 100%;
				min-width: 0;
				box-sizing: border-box;
				font-size: 14px;
			}

			.pptx-ng-inspector__row {
				flex-wrap: wrap;
				gap: 0.5rem;
			}

			.pptx-ng-inspector__label {
				min-width: 28px;
			}

			.pptx-ng-inspector__input {
				flex: 1 1 auto;
				min-height: 44px;
				font-size: 16px; /* prevents iOS auto-zoom on focus */
				padding: 6px 8px;
			}

			.pptx-ng-inspector__input--number {
				width: auto;
				min-width: 72px;
			}

			.pptx-ng-inspector__row--pairs {
				display: grid;
				grid-template-columns: auto minmax(0, 1fr) auto minmax(0, 1fr);
				align-items: center;
				column-gap: 0.5rem;
			}

			.pptx-ng-inspector__row--pairs .pptx-ng-inspector__input--number {
				min-width: 0;
				width: 100%;
			}

			.pptx-ng-inspector__color {
				width: 44px;
				height: 44px;
			}

			.pptx-ng-inspector__toggle {
				min-width: 44px;
				width: auto;
				flex: 1 1 auto;
				height: 44px;
				font-size: 15px;
			}

			.pptx-ng-inspector__btn {
				min-width: 44px;
				min-height: 44px;
				padding: 8px 10px;
				font-size: 13px;
			}
		}

		.pptx-ng-inspector__toggle.is-mixed {
			outline: 1px dashed currentColor;
			outline-offset: -3px;
		}

		.pptx-ng-inspector__toggle.is-active {
			background: var(--pptx-inspector-active, #0078d4);
			border-color: var(--pptx-inspector-active, #0078d4);
			color: #fff;
		}

		.pptx-ng-inspector__btn {
			flex: 1;
			padding: 3px 6px;
			background: var(--pptx-inspector-input-bg, #2d2d2d);
			border: 1px solid var(--pptx-inspector-border, #444);
			color: inherit;
			border-radius: 3px;
			cursor: pointer;
			font-size: 11px;
			white-space: nowrap;
		}

		.pptx-ng-inspector__btn:hover {
			background: var(--pptx-inspector-hover, #3a3a3a);
		}

		.pptx-ng-inspector__btn--danger {
			color: var(--pptx-inspector-danger, #f47c7c);
			border-color: var(--pptx-inspector-danger-border, #6b2a2a);
		}

		.pptx-ng-inspector__btn--danger:hover {
			background: var(--pptx-inspector-danger-hover, #4a1a1a);
		}
	`,
})
export class InspectorPanelComponent {
	/** The single selected element whose properties are being edited. */
	readonly element = input.required<PptxElement>();
	/** Zero-based index of the active slide. */
	readonly slideIndex = input.required<number>();
	/** Whether mutation controls in the inspector are enabled. */
	readonly canEdit = input<boolean>(true);

	protected readonly editor = inject(EditorStateService);

	/** The shared Size & Position descriptors (X, Y, W, H, rotation). */
	protected readonly geometrySections = computed(() => sizePositionSections(this.el()));
	private readonly translation = inject(TranslateService, { optional: true });
	private readonly inlineEditing = inject(ViewerCanvasEditingService, { optional: true });
	protected readonly zoomCoverState = computed(() => ({
		element: this.el(),
		disabled: !this.canEdit(),
		translate: (key: string) => this.translation?.instant(key) ?? key,
	}));

	protected onZoomCoverPatch(event: Event): void {
		if (this.canEdit()) this.onGeometryPatch((event as ZoomCoverPatchEvent).detail);
	}

	/**
	 * Optional: absent when the panel is rendered outside a viewer. The ribbon's
	 * "Animation Panel" bumps {@link ViewerInspectorPanelService.animationPanelRequest};
	 * every bump expands the Animation section below, so the effect-sound and
	 * after-animation rows are visible the way React's and Vue's inspectors
	 * show them (their animation controls are never behind a collapsed group).
	 */
	private readonly inspectorPane = inject(ViewerInspectorPanelService, { optional: true });
	private readonly tableSelection = inject(TableSelectionService, { optional: true });
	/** The ribbon gallery's layout switch: it waits for the layout library. */
	protected readonly layoutSwitch = inject(SmartArtLayoutSwitchService, { optional: true });

	/**
	 * The ribbon request count at which the user last collapsed the Animation
	 * section by hand (`null` = not collapsed). Resets whenever a different
	 * element is selected, so each selection starts from the automatic rule.
	 */
	private readonly animationManuallyClosedAt = linkedSignal<PptxElement, number | null>({
		source: this.element,
		computation: () => null,
	});

	/**
	 * Optional: absent in a standalone-thumbnail/export render context.
	 * Feeds the table properties panel's "Edit style..." (`tableStyleMap`),
	 * see {@link onTableStyleMapChange} / {@link onDeleteTableStyle}.
	 */
	protected readonly loader = inject(LoadContentService, { optional: true });

	/** Reactive viewport / pointer flags (drives the bottom-sheet layout). */
	protected readonly mobile = inject(IsMobileService);

	/** "Recent colours" row backing the fill/stroke/text colour pickers below. */
	protected readonly recentColors = inject(RecentColorsService);

	/**
	 * Root class list: gains the `is-mobile` modifier under the mobile
	 * breakpoint so the panel becomes a full-width, touch-sized bottom sheet.
	 * See {@link inspectorRootClass}.
	 */
	protected readonly inspectorClass = computed(() => inspectorRootClass(this.mobile.isMobile()));

	/** Alias so the template can call el() without conflicting with Angular internals. */
	protected readonly el = computed(() => this.element());

	/**
	 * Stable identity key for the selected element. Only changes when a
	 * *different* element is selected. The seed signal below is keyed on this so
	 * input [value] bindings never get rewritten while the user is typing into
	 * the currently-selected element (caret-reset / keyboard-dismiss guard).
	 */
	protected readonly elementKey = computed(() => this.el().id);
	/** The selection the Format pane formats (primary first); edits still go to `el()`. */
	protected readonly formatElements = computed(() =>
		formatSelectionElements(
			this.el(),
			this.editor.selectedIds(),
			// By id through the deck, so inherited template elements and group members count too.
			this.editor
				.selectedIds()
				.flatMap((id) => this.editor.elementById(this.slideIndex(), id) ?? []),
		),
	);

	constructor() {
		inject(FormatSelectionService).elements = this.formatElements;
	}

	/** Whether the selection disagrees on what a control drawn here shows. */
	protected readonly mixed = injectMixedControls();

	/** What the fields of the sections below read on the rest of the selection. */
	protected readonly sameElement = (element: PptxElement) => element;
	protected readonly sameTable = (element: PptxElement) =>
		element.type === 'table' ? element : undefined;

	/**
	 * One-shot seed of every editable field's initial display value, recomputed
	 * only when `elementKey` changes (i.e. on selection change), NOT on every
	 * edit commit. Bound to each <input>'s [value] so Angular re-evaluating the
	 * binding during change-detection always yields the same value mid-edit and
	 * therefore never rewrites the element's `.value` / resets the caret.
	 */
	protected readonly seed = computed(() => {
		// Depend on elementKey for stability, then read the element once.
		this.elementKey();
		const cur = this.el();
		return {
			opacity: cur.opacity ?? 1,
			fillColor: fillColorOf(cur),
			strokeColor: strokeColorOf(cur),
			textColor: textColorOf(cur),
			fontSize: fontSizeOf(cur),
		};
	});

	/** The style of the words that were selected when the user came to the pane, or of the box. */
	private readonly characterStyle = injectLiveCharacterStyle(() => this.el());
	/** The element with that style in front, for the character controls to read. */
	protected readonly characterElement = computed<PptxElement>(() => {
		const cur = this.el();
		const textStyle = this.characterStyle();
		return hasTextProperties(cur) && textStyle !== cur.textStyle ? { ...cur, textStyle } : cur;
	});
	/** The element with those words alone; what a toggle starts from. */
	private readonly characters = computed(() =>
		this.characterElement() === this.el() ? this.el() : elementAtLiveSelection(this.el()),
	);
	/** {@link seed} for the character fields, which show those words as they are now. */
	protected readonly characterSeed = computed(() => {
		const cur = this.characterElement();
		return cur === this.el()
			? this.seed()
			: { textColor: textColorOf(cur), fontSize: fontSizeOf(cur) };
	});

	/**
	 * Whether the element carries a lock that stops a canvas gesture, resolved by
	 * the SHARED predicate so all five bindings agree on what "locked" means
	 * (previously a hand-rolled `noMove || noSelect` that omitted `noResize`, so a
	 * resize-locked shape showed as unlocked while the canvas refused the drag).
	 */
	protected readonly isLocked = computed(() => isElementLocked(this.el()));

	/** Whether the element supports shape-style (fill/stroke) editing. */
	protected readonly hasShape = computed(() => hasShapeProperties(this.el()));

	/**
	 * LIVE (not `seed()`-frozen) fill/stroke colour + ref, read fresh from the
	 * element on every change so the theme-swatch grid's highlight tracks the
	 * current colour right after a pick, unlike the caret-preserving `seed()`
	 * fields the native `<input type="color">`s bind to.
	 */
	protected readonly liveFillColor = computed(() => fillColorOf(this.el()));
	protected readonly liveStrokeColor = computed(() => strokeColorOf(this.el()));
	protected readonly fillColorRef = computed<PptxThemeColorRef | undefined>(() => {
		const cur = this.el();
		return hasShapeProperties(cur) ? cur.shapeStyle?.fillColorRef : undefined;
	});
	protected readonly strokeColorRef = computed<PptxThemeColorRef | undefined>(() => {
		const cur = this.el();
		return hasShapeProperties(cur) ? cur.shapeStyle?.strokeColorRef : undefined;
	});

	/** Whether the element supports text-style editing. */
	protected readonly hasText = computed(() => hasTextProperties(this.el()));

	/** LIVE text colour + ref (see {@link liveFillColor}'s doc for why not `seed()`). */
	protected readonly liveTextColor = computed(() => textColorOf(this.characterElement()));
	protected readonly textColorRef = computed<PptxThemeColorRef | undefined>(
		() => this.characterStyle()?.colorRef,
	);

	// -- Computed display values (toggles only: buttons, no caret risk) -------

	protected readonly currentBold = computed(() => isBold(this.characters()));
	protected readonly currentItalic = computed(() => isItalic(this.characters()));
	protected readonly currentUnderline = computed(() => isUnderline(this.characters()));

	protected readonly tableText = TABLE_TEXT_SECTIONS;
	/** The selected cells its spacing and indents are about; undefined for every cell. */
	private readonly tableCells = computed(() => {
		const element = this.el();
		return element.type === 'table'
			? tableFontCells(element, this.tableSelection?.selection())
			: undefined;
	});
	protected readonly tableParagraphFields = computed(() =>
		tableParagraphSections(this.tableCells()),
	);
	protected readonly tableParagraph = computed(() =>
		tableParagraphTarget(this.el(), this.tableCells()),
	);
	protected readonly tableParagraphOf = (element: PptxElement) => tableParagraphTarget(element);
	/** The selected element narrowed to a table, or undefined. */
	protected readonly tableEl = computed(() =>
		this.el().type === 'table' ? (this.el() as TablePptxElement) : undefined,
	);
	/** The selected element narrowed to a chart, or undefined. */
	protected readonly chartEl = computed(() =>
		this.el().type === 'chart' ? (this.el() as ChartPptxElement) : undefined,
	);
	protected readonly imageEl = computed(() =>
		ImagePropertiesPanelComponent.supports(this.el()) ? this.el() : undefined,
	);
	/**
	 * The selected element, or `undefined`, gating
	 * `AccessibilityTextPanelComponent` (alt text / title) via shared's
	 * `shouldShowAccessibilitySection`: true for a plain shape, text box,
	 * connector, and every graphic-frame kind (table/chart/smartArt/media/ole).
	 * A picture's own alt text lives in `imageEl` above instead.
	 */
	protected readonly accessibilityTextEl = computed(() =>
		AccessibilityTextPanelComponent.supports(this.el()) ? this.el() : undefined,
	);
	protected readonly mediaEl = computed(() =>
		this.el().type === 'media' ? (this.el() as MediaPptxElement) : undefined,
	);

	/** The selected element narrowed to SmartArt, or undefined. */
	protected readonly smartArtEl = computed(() =>
		this.el().type === 'smartArt' ? (this.el() as SmartArtPptxElement) : undefined,
	);

	/** The selected SmartArt element's data model, or undefined. */
	protected readonly smartArtData = computed<PptxSmartArtData | undefined>(
		() => this.smartArtEl()?.smartArtData,
	);

	/**
	 * Commit an updated SmartArt data model as one history entry. Patching only
	 * `smartArtData` routes through the same `EditorStateService.updateElement`
	 * path as every other inspector section, so undo/redo and persistence work
	 * identically.
	 */
	protected onSmartArtDataChange(smartArtData: PptxSmartArtData): void {
		// Reflow `drawingShapes` back from the layout engine when the edit cleared
		// them (every structural/text/style op does) -- otherwise the renderer
		// falls back to the generic SVG layout for every node, not just the one
		// just edited.
		const el = this.el();
		const reflowed = rebuildDrawingShapesIfCleared(
			smartArtData,
			smartArtData.layout,
			resolvePalette(smartArtData),
			smartArtData.style ?? 'flat',
			el.id,
			{ width: el.width, height: el.height },
		);
		this.editor.updateElement(this.slideIndex(), el.id, {
			smartArtData: reflowed,
		} as Partial<PptxElement>);
	}

	/** Toggle element lock. Shared owns which flags that writes. */
	protected onLockToggle(): void {
		this.onPatch({ locks: elementLockTogglePatch(!this.isLocked()) } as Partial<PptxElement>);
	}

	/** Commit a partial-element patch from an advanced sub-panel as one history entry. */
	protected onPatch(patch: Partial<PptxElement>): void {
		this.commitFormat(patch);
	}

	protected onTableParagraph(change: Partial<TextStyle>): void {
		this.commitFormat(tableParagraphPatch(this.el(), this.tableCells(), change));
	}

	/**
	 * Commit an edit of the primary element and, in the same undo step, the
	 * fields it changed on the rest of the selection (shared `planFormatFanOut`).
	 */
	private commitFormat(patch: Partial<PptxElement>, id?: string): void {
		// The patch may carry the runs of the text being typed, so it needs that editor to be open.
		const target = () => {
			const current = id ?? this.el().id;
			return this.inlineEditing?.editingId() === current ? current : undefined;
		};
		if (deferWhileComposing(target, () => this.commitFormat(patch, id))) {
			return;
		}
		// The element as the deck holds it now: `el()` can still show the last previewed shade of a
		// colour drag, which the settled pick would then look like no change against.
		const cur = this.elementLookup(id ?? this.el().id) ?? this.el();
		const selection = formatSelectionElements(
			cur,
			this.editor.selectedIds(),
			this.editor.selectedIds().flatMap((other) => this.elementLookup(other) ?? []),
		);
		const others = planFormatFanOut(cur, patch, selection);
		// While the text is being typed into, the change goes over what the editor holds.
		const editing = this.inlineEditing;
		const live =
			editing?.editingId() === cur.id
				? formatLiveText(cur, patch, {
						read: () => editing.readInlineSnapshot(),
						format: (next) => editing.formatInlineSnapshot(next),
					})
				: // Paragraphs left for the pane are still the ones a paragraph field changes.
					liveTextFormatPatch(cur, patch);
		// Empty when the paragraphs it was for are gone.
		if (live && Object.keys(live).length > 0) {
			this.editor.updateElements(this.slideIndex(), [{ id: cur.id, patch: live }, ...others]);
		}
	}

	/** Commit a fully-replaced element (table/chart data editors) as one history entry. */
	protected onElementReplace(updated: PptxElement): void {
		this.editor.updateElement(this.slideIndex(), updated.id, updated as Partial<PptxElement>);
	}

	/**
	 * Table style DEFINITION edits ("Edit style...") are a whole-map
	 * replacement or a delete, never a per-element patch, so they bypass
	 * {@link onElementReplace} entirely and write straight to the loader's
	 * `tableStyleMap`/`tableStylesToDelete` signals. `applyTableStyleMapChange`/
	 * `applyTableStyleDelete` (shared) keep `tableStylesToDelete` in sync, the
	 * accumulator {@link LoadContentService.saveSlides} forwards via
	 * `tableStyleSaveOptions`.
	 */
	protected onTableStyleMapChange(nextMap: ParsedTableStyleMap): void {
		if (!this.loader) {
			return;
		}
		const result = applyTableStyleMapChange(
			{
				tableStyleMap: this.loader.tableStyleMap(),
				tableStylesToDelete: this.loader.tableStylesToDelete(),
			},
			nextMap,
		);
		this.loader.tableStyleMap.set(result.tableStyleMap);
		this.loader.tableStylesToDelete.set(result.tableStylesToDelete);
		this.editor.dirty.set(true);
	}

	/** Record a styleId for save-time removal from `ppt/tableStyles.xml`. */
	protected onDeleteTableStyle(styleId: string): void {
		if (!this.loader) {
			return;
		}
		const result = applyTableStyleDelete(
			{
				tableStyleMap: this.loader.tableStyleMap(),
				tableStylesToDelete: this.loader.tableStylesToDelete(),
			},
			styleId,
		);
		this.loader.tableStyleMap.set(result.tableStyleMap);
		this.loader.tableStylesToDelete.set(result.tableStylesToDelete);
		this.editor.dirty.set(true);
	}

	/** The active slide's element-animation list (animations live on the slide). */
	protected readonly slideAnimations = computed<readonly PptxElementAnimation[]>(
		() => this.editor.slides()[this.slideIndex()]?.animations ?? [],
	);
	/**
	 * The Animation section starts expanded for an element that already carries
	 * an effect, so its authoring rows (effect sound, after-animation, timing)
	 * are visible on selection the way React's and Vue's inspectors show them;
	 * the ribbon's "Animation Panel" expands it on demand for any element. A
	 * manual collapse sticks until the next ribbon request (the request counter
	 * moves past the value recorded at collapse time), so the section really
	 * re-opens on every click. Pure signals, no DOM effect: the panel stays
	 * constructible in a plain injector (this package's TestBed-free tests).
	 */
	protected readonly animationSectionOpen = computed(() => {
		const request = this.inspectorPane?.animationPanelRequest() ?? 0;
		if (this.animationManuallyClosedAt() === request) {
			return false;
		}
		return (
			request > 0 ||
			this.slideAnimations().some((animation) => animation.elementId === this.element().id)
		);
	});

	/** `<details>` toggle: remember a manual collapse against the current ribbon request count. */
	protected onAnimationSectionToggle(event: Event): void {
		const open = (event.target as HTMLDetailsElement).open;
		this.animationManuallyClosedAt.set(
			open ? null : (this.inspectorPane?.animationPanelRequest() ?? 0),
		);
	}
	/** Read-only anchors for the active slide's deck-native effect groups. */
	protected readonly slideAnimationTimelineAnchors = computed<
		readonly PptxAnimationTimelineAnchor[]
	>(() => this.editor.slides()[this.slideIndex()]?.animationTimelineAnchors ?? []);
	protected readonly slideElements = computed<readonly PptxElement[]>(
		() => this.editor.slides()[this.slideIndex()]?.elements ?? [],
	);

	/** Commit an updated slide-level animation list as one history entry. */
	protected onAnimationsChange(animations: PptxElementAnimation[]): void {
		this.editor.updateSlide(this.slideIndex(), { animations });
	}

	// ── Position & size ──────────────────────────────────────────────────────

	/**
	 * Commit a Size & Position field: a move or resize goes through the
	 * editor's geometry operations, a rotation through a plain element update.
	 */
	protected onGeometryPatch(patch: ElementGeometryPatch): void {
		const cur = this.el();
		const slide = this.slideIndex();
		if (this.formatElements().length > 1) {
			this.commitFormat(patch as Partial<PptxElement>);
			return;
		}
		if ('children' in patch || 'tableData' in patch) {
			// The members of a group and the rows of a table go along in the same undo step.
			this.editor.updateElement(slide, cur.id, patch as Partial<PptxElement>);
			return;
		}
		if (patch.x !== undefined || patch.y !== undefined) {
			this.editor.setPosition(slide, cur.id, patch.x ?? cur.x, patch.y ?? cur.y);
		}
		if (patch.width !== undefined || patch.height !== undefined) {
			this.editor.resize(slide, cur.id, patch.width ?? cur.width, patch.height ?? cur.height);
		}
		const { x: _x, y: _y, width: _width, height: _height, ...options } = patch;
		if (Object.keys(options).length) this.editor.updateElement(slide, cur.id, options);
	}

	// ── Opacity ──────────────────────────────────────────────────────────────

	protected onOpacityChange(event: Event): void {
		const val = numberFromEvent(event);
		if (val === null) {
			return;
		}
		const clamped = Math.min(1, Math.max(0, val));
		this.commitFormat({ opacity: clamped } as Partial<PptxElement>);
	}

	/** The deck's element `id` now: what a colour drag the selection left goes back on. */
	protected readonly elementLookup = (id: string): PptxElement | undefined =>
		this.editor.elementById(this.slideIndex(), id);

	/**
	 * Show an effects colour drag's shade without an undo step, merged into the
	 * style of the element it names (the selection, or one the drag has left).
	 */
	protected onEffectPreview(preview: { patch: Partial<ShapeStyle>; target: string }): void {
		const slide = this.slideIndex();
		const owner = this.editor.elementById(slide, preview.target);
		if (owner) {
			this.editor.previewElement(
				slide,
				preview.target,
				formatEditPatch(owner, { shapeStyle: preview.patch }),
			);
		}
	}

	// ── Native colour pickers (live while dragging) ──────────────────────────

	/**
	 * The fill, line and text colour pickers, live while the user drags (the
	 * shared `createLiveColorInput` rule). Each shade is a patch on the element
	 * as the deck holds it now; a native pick clears any theme ref like every
	 * custom colour.
	 */
	protected readonly fillColorInput = this.liveColorInput(fillColorOf, (cur, hex) =>
		formatEditPatch(cur, { shapeStyle: shapeFillChange(hex) }),
	);
	protected readonly strokeColorInput = this.liveColorInput(strokeColorOf, (cur, hex) =>
		formatEditPatch(cur, { stroke: { color: hex } }),
	);
	protected readonly textColorInput = this.liveColorInput(textColorAtHeldSelection, (cur, hex) =>
		formatEditPatch(cur, { textStyle: { color: hex, colorRef: undefined } }),
	);

	/** A colour input's `input`, `change` or `blur`, for its live colour controller. */
	protected onLiveColor(control: LiveColorInput, event: Event): void {
		handleLiveColorEvent(control, event);
	}

	private liveColorInput(
		colorOf: (el: PptxElement) => string,
		patch: (el: PptxElement, hex: string) => Partial<PptxElement>,
	): LiveColorInput {
		return createLiveColorInput<PptxElement, Partial<PptxElement>>({
			// The deck's own element, not the one last rendered: a drag rebases on it.
			read: () => {
				const id = this.el().id;
				const cur = this.editor.elementById(this.slideIndex(), id) ?? this.el();
				return { key: id, color: colorOf(cur), value: cur };
			},
			patch,
			lookup: (key) => this.elementLookup(key),
			preview: (next, key) => this.editor.previewElement(this.slideIndex(), key, next),
			commit: (next, key) => this.commitFormat(next, key),
			remember: (hex) => this.recentColors.push(hex),
		});
	}

	// ── Fill & stroke ────────────────────────────────────────────────────────

	/** Recent-colours row pick: one committed edit, clearing any stored ref like a native pick. */
	protected onFillColorPick(color: string): void {
		this.commitFillColor(color, undefined);
	}

	/** Theme-swatch pick: commits BOTH the resolved hex and the ref, so the fill follows a later theme change. */
	protected onFillThemeColor(commit: ThemeColorPickerCommit): void {
		this.commitFillColor(commit.hex, commit.ref);
	}

	private commitFillColor(color: string, ref?: PptxThemeColorRef): void {
		this.commitFormat(formatEditPatch(this.el(), { shapeStyle: shapeFillChange(color, ref) }));
		this.recentColors.push(color);
	}

	/** Recent-colours row pick: one committed edit, clearing any stored ref like a native pick. */
	protected onStrokeColorPick(color: string): void {
		this.commitStrokeColor(color, undefined);
	}

	/** Theme-swatch pick: commits BOTH the resolved hex and the ref, so the stroke follows a later theme change. */
	protected onStrokeThemeColor(commit: ThemeColorPickerCommit): void {
		this.commitStrokeColor(commit.hex, commit.ref);
	}

	private commitStrokeColor(color: string, ref?: PptxThemeColorRef): void {
		this.commitFormat(formatEditPatch(this.el(), { stroke: { color, ref } }));
		this.recentColors.push(color);
	}

	// ── Text style ───────────────────────────────────────────────────────────

	/** Recent-colours row pick: one committed edit, clearing any stored ref like a native pick. */
	protected onTextColorPick(color: string): void {
		this.commitTextColor(color, undefined);
	}

	/** Theme-swatch pick: commits BOTH the resolved hex and the ref, so the text colour follows a later theme change. */
	protected onTextThemeColor(commit: ThemeColorPickerCommit): void {
		this.commitTextColor(commit.hex, commit.ref);
	}

	private commitTextStyle(textStyle: Partial<TextStyle>): void {
		this.commitFormat(formatEditPatch(this.el(), { textStyle }));
	}

	private commitTextColor(color: string, ref?: PptxThemeColorRef): void {
		this.commitTextStyle({ color, colorRef: ref });
		this.recentColors.push(color);
	}

	protected onFontSizeChange(event: Event): void {
		const val = numberFromEvent(event);
		if (val === null || val < 1) {
			return;
		}
		this.commitTextStyle({ fontSize: textFontSizePtToPx(val) });
	}

	protected onBoldToggle(): void {
		this.commitTextStyle({ bold: this.mixed('bold') || !this.currentBold() });
	}

	protected onItalicToggle(): void {
		this.commitTextStyle({ italic: this.mixed('italic') || !this.currentItalic() });
	}

	protected onUnderlineToggle(): void {
		this.commitTextStyle({ underline: this.mixed('underline') || !this.currentUnderline() });
	}
}

// ── Pure helpers (no Angular / DOM; unit-testable without TestBed) ────────────

/**
 * Map the mobile flag to the inspector root class list. On mobile the panel
 * gains the `is-mobile` modifier that makes it a full-width, touch-sized
 * bottom-sheet body (the orchestrator host wraps it with the drawer chrome).
 */
export function inspectorRootClass(isMobile: boolean): string {
	return isMobile ? 'pptx-ng-inspector is-mobile' : 'pptx-ng-inspector';
}

// ── Module-private helpers ───────────────────────────────────────────────────

/** Extract a finite number from an input change event, or null if invalid. */
function numberFromEvent(event: Event): number | null {
	const target = event.target;
	if (!(target instanceof HTMLInputElement)) {
		return null;
	}
	const parsed = parseFloat(target.value);
	return Number.isFinite(parsed) ? parsed : null;
}
