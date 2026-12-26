import {
	ChangeDetectionStrategy,
	Component,
	CUSTOM_ELEMENTS_SCHEMA,
	computed,
	inject,
	input,
} from '@angular/core';
import { TranslatePipe, TranslateService } from '@ngx-translate/core';
import type { RibbonHomeRequestEvent } from 'ooxml-ui/pptx';
import {
	COMMON_FONT_SIZES,
	fontHomeControls,
	fontPickerHomeControls,
	deferWhileComposing,
	describeFontSizeStepPatch,
	liveTextFormatPatch,
	mergeHostFontFamilies,
	stepFontSizePt,
	textFontFamilyPatch,
	textFontSizePatch,
	textFontSizePtToPx,
	textFontSizePxToPt,
} from 'ooxml-ui/pptx';
import { resolveDefaultFontFamily } from 'ooxml-ui/pptx/render/font-catalog';
import type { ChangeCaseMode } from 'ooxml-ui/pptx/render/text-case-transform';
import type { PptxElement, PptxThemeColorRef } from 'pptx-viewer-core';

import { CustomFontsService } from './custom-fonts.service';
import { EditorStateService } from './editor-state.service';
import { EmbeddedFontsService } from './embedded-fonts.service';
import { injectLiveFont } from './live-paragraph-style';
import { LoadContentService } from './load-content.service';
import { RecentColorsService } from './recent-colors.service';
import { fontHomeAction } from './ribbon-font-home';
import { tableFontCells, tableFontRequestPatch, tableFontStyle } from './ribbon-font-table';
import { homeLanguage, homeTranslator } from './ribbon-home-lang';
import { injectMixedHome } from './ribbon-home-mixed';
/**
 * ribbon-font-controls.component.ts: the ribbon's reusable Font control group,
 * shared by the Home and Text tabs. A thin adapter: the family/size fields are
 * `pptx-ui-ribbon-home-font-picker`, and the character strip, spacing, case,
 * font colour and highlight are `pptx-ui-ribbon-home-font`. This component
 * reflects the selection into them and runs each typed intent through the
 * editor's undoable patch path.
 */
import {
	isTextElement,
	patchTextStyle,
	selectedTextStyleOf,
	textStyleOf,
	transformSelectedTextCase,
	updateTextSelection,
} from './ribbon-text-helpers';
import { TableSelectionService } from './table-selection.service';
import { ViewerCanvasEditingService } from './viewer-canvas-editing.service';

/**
 * The Home/Text tab's size dropdown + grow/shrink ladder. Sourced from shared
 * so it cannot drift from the other bindings' Font control group.
 */
export const FONT_SIZES = COMMON_FONT_SIZES;

/**
 * Next PowerPoint point-size preset in the requested direction.
 *
 * Thin wrapper over shared's `stepFontSizePt`, which now owns the ladder-step
 * logic (Ctrl+Shift+>/< and Ctrl+]/[ need the identical behaviour in every
 * binding); kept under this name/signature so the ribbon's existing callers
 * are unaffected.
 */
export function steppedFontSizePt(current: number, direction: 1 | -1): number {
	return stepFontSizePt(current, direction === 1 ? 'increase' : 'decrease');
}
@Component({
	selector: 'pptx-ribbon-font-controls',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	host: { class: 'contents' },
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	imports: [TranslatePipe],
	templateUrl: './ribbon-font-controls.component.html',
})
export class RibbonFontControlsComponent {
	private readonly editor = inject(EditorStateService);
	private readonly inlineEditing = inject(ViewerCanvasEditingService, { optional: true });
	private readonly translation = inject(TranslateService, { optional: true });

	readonly slideIndex = input<number>(0);
	readonly canEdit = input<boolean>(false);
	readonly selectedElement = input<PptxElement | null>(null);

	private readonly loader = inject(LoadContentService, { optional: true });
	private readonly customFonts = inject(CustomFontsService, { optional: true });
	private readonly fontsService = inject(EmbeddedFontsService, { optional: true });
	private readonly recentColors = inject(RecentColorsService, { optional: true });
	private readonly tableSelection = inject(TableSelectionService, { optional: true });
	private readonly language = homeLanguage(this.translation);
	private readonly showMixed = injectMixedHome(() => this.slideIndex());

	/**
	 * Theme major/minor latin faces. Read from DI rather than taken as inputs
	 * because this component renders in two different ribbon hosts, and both
	 * would otherwise have to thread the same three values down.
	 */
	protected readonly themeFonts = computed(() => ({
		heading: this.loader?.theme()?.fontScheme?.majorFont?.latin,
		body: this.loader?.theme()?.fontScheme?.minorFont?.latin,
	}));

	protected isText(): boolean {
		return isTextElement(this.selectedElement());
	}

	/** Current text style of the selection (for active-state highlighting). */
	protected readonly curStyle = computed(
		() =>
			tableFontStyle(this.selectedElement(), this.tableSelection?.selection()) ??
			textStyleOf(this.selectedElement()),
	);

	protected curFontFamily(): string {
		return (
			this.curStyle()?.fontFamily ??
			resolveDefaultFontFamily(
				(this.selectedElement() as { placeholderType?: string } | null)?.placeholderType,
				this.themeFonts(),
			)
		);
	}
	protected curFontSize(): number {
		// Mirror React's HomeSection default (24) shown when nothing is selected.
		const fontSize = this.curStyle()?.fontSize;
		return fontSize === undefined ? 24 : textFontSizePxToPt(fontSize);
	}
	/** Current font colour of the selection (for the swatch + active-state ring). */
	protected curColor(): string {
		return this.curStyle()?.color ?? '#000000';
	}
	/** Current font colour's theme ref, if any (highlights the matching theme swatch). */
	protected curColorRef(): PptxThemeColorRef | undefined {
		return this.curStyle()?.colorRef;
	}
	/** Current highlight colour of the selection (for the swatch + active-state ring). */
	protected curHighlight(): string {
		return this.curStyle()?.highlightColor ?? '#ffff00';
	}
	/** Current character spacing of the selection (for dropdown state). */
	protected curCharSpacing(): number {
		return this.curStyle()?.characterSpacing ?? 0;
	}

	/** State for the shared character strip, spacing, case and colour controls. */
	protected fontView() {
		const style = this.curStyle();
		const translate = homeTranslator(this.translation, this.language, ['font']);
		return {
			controls: this.showMixed(
				fontHomeControls({
					enabled: this.enabled(),
					bold: Boolean(style?.bold),
					italic: Boolean(style?.italic),
					underline: Boolean(style?.underline),
					strikethrough: Boolean(style?.strikethrough),
					shadow: Boolean(style?.textShadowColor),
					characterSpacing: this.curCharSpacing(),
					fontColor: {
						value: this.curColor(),
						ref: this.curColorRef(),
						themeColors: this.loader?.themeColorMap(),
						recent: this.recentColors?.recent(),
					},
					highlight: { value: this.curHighlight(), recent: this.recentColors?.recent() },
				}),
				{ table: this.table() },
			),
			translate,
		};
	}

	/** The font of the text a pick changes; a field is empty where that text has several. */
	private readonly liveFont = injectLiveFont(() => ({
		element: this.selectedElement(),
		themeFonts: this.themeFonts(),
		cells: this.table()?.cells,
	}));

	/** The selected table and its selected cells. */
	private table() {
		const element = this.selectedElement();
		return element?.type === 'table'
			? { id: element.id, cells: tableFontCells(element, this.tableSelection?.selection()) }
			: undefined;
	}

	/** Font family and size fields. */
	protected pickerView() {
		const translate = homeTranslator(this.translation, this.language, ['font-picker']);
		return {
			controls: this.showMixed(
				fontPickerHomeControls(
					{
						enabled: this.enabled(),
						fontFamily: this.liveFont().fontFamily ?? this.curFontFamily(),
						fontSize: this.liveFont().fontSize ?? this.curFontSize(),
						themeFonts: this.themeFonts(),
						embeddedFonts: (this.loader?.embeddedFonts() ?? []).map((font) => font.name),
						// The host's fonts (the `fonts` input) first, then those added in Options.
						customFonts: mergeHostFontFamilies(
							this.fontsService?.hostFontFamilies(),
							this.customFonts?.registeredFamilies(),
						),
					},
					translate,
				),
				{ table: this.table(), themeFonts: this.themeFonts() },
			),
			translate,
		};
	}

	private enabled(): boolean {
		return this.canEdit() && (this.isText() || this.selectedElement()?.type === 'table');
	}

	/** A selected table formats every run of its selected cells (shared op). */
	private tableRequest(id: string, value: unknown, mixed?: boolean): boolean {
		const element = this.selectedElement();
		const patch = tableFontRequestPatch(
			element,
			this.tableSelection?.selection(),
			id,
			value,
			mixed,
		);
		if (!element || !patch) {
			return false;
		}
		updateTextSelection(this.editor, this.slideIndex(), element, patch);
		return true;
	}

	protected pickerRequest(event: Event): void {
		const { id, value } = (event as RibbonHomeRequestEvent).detail;
		if (this.tableRequest(id, value)) {
			return;
		}
		if (id === 'home.font.fontFamily') {
			this.patchFontFamily(String(value));
		} else if (id === 'home.font.fontSize') {
			this.patchFontSize(textFontSizePtToPx(Number(value)));
		}
	}

	protected fontRequest(event: Event): void {
		const { id, value, ref, mixed } = (event as RibbonHomeRequestEvent).detail;
		if (this.tableRequest(id, value, mixed)) {
			if (id === 'home.font.fontColor' || id === 'home.font.highlightColor') {
				this.recentColors?.push(String(value));
			}
			return;
		}
		const action = fontHomeAction(id);
		if (action?.kind === 'toggle') {
			this.toggleStyle(action.flag, mixed);
		} else if (action?.kind === 'shadow') {
			this.toggleShadow(mixed);
		} else if (action?.kind === 'step') {
			this.stepFontSize(action.direction);
		} else if (action?.kind === 'clear') {
			this.clearFormatting();
		} else if (id === 'home.font.characterSpacing') {
			this.patch({ characterSpacing: Number(value) });
		} else if (id === 'home.font.changeCase') {
			this.changeCase(value as ChangeCaseMode);
		} else if (id === 'home.font.fontColor') {
			this.patch({ color: String(value), colorRef: ref });
			this.recentColors?.push(String(value));
		} else if (id === 'home.font.highlightColor') {
			this.patch({ highlightColor: String(value) });
			this.recentColors?.push(String(value));
		}
	}

	/** `mixed`: some selected elements have it already, and the others get it too. */
	protected toggleShadow(mixed = false): void {
		const has = !mixed && Boolean(this.selectedStyle()?.textShadowColor);
		this.patch(
			has
				? {
						textShadowColor: undefined,
						textShadowBlur: undefined,
						textShadowOffsetX: undefined,
						textShadowOffsetY: undefined,
					}
				: {
						textShadowColor: '#000000',
						textShadowBlur: 4,
						textShadowOffsetX: 1,
						textShadowOffsetY: 1,
						textShadowOpacity: 0.5,
					},
		);
	}
	private changeCase(mode: ChangeCaseMode): void {
		transformSelectedTextCase(
			this.editor,
			this.slideIndex(),
			this.selectedElement(),
			mode,
			this.inlineEditing?.readInlineSnapshot(),
			() => this.inlineEditing?.endInlineListSession(),
		);
	}

	protected toggleStyle(
		key: 'bold' | 'italic' | 'underline' | 'strikethrough',
		mixed = false,
	): void {
		this.patch({ [key]: mixed || !this.selectedStyle()?.[key] });
	}
	/** Step the selection's font size up or down through the FONT_SIZES ladder. */
	protected stepFontSize(direction: 1 | -1): void {
		const px = this.selectedStyle()?.fontSize;
		const current = px === undefined ? this.curFontSize() : textFontSizePxToPt(px);
		this.patchFontSize(textFontSizePtToPx(steppedFontSizePt(current, direction)), (pt) =>
			steppedFontSizePt(pt, direction),
		);
	}
	/** The style a toggle or step starts from: of the text selected in the open editor, if any. */
	private selectedStyle() {
		return this.isText() ? selectedTextStyleOf(this.selectedElement()) : this.curStyle();
	}
	/** `step` says how a size step goes on from the size of another selected element. */
	private patchFontSize(fontSize: number, step?: (pt: number) => number): void {
		this.patchWholeBox({ fontSize }, (element) => {
			const patch = textFontSizePatch(element, fontSize);
			return step ? describeFontSizeStepPatch(patch, step) : patch;
		});
	}
	/**
	 * Font family follows the size: with no inline selection it goes to every
	 * run, since the body style alone does not reach runs naming their own font.
	 */
	private patchFontFamily(fontFamily: string): void {
		this.patchWholeBox({ fontFamily }, (element) => textFontFamilyPatch(element, fontFamily));
	}
	private patchWholeBox(
		stylePatch: Parameters<typeof patchTextStyle>[3],
		wholeBox: (element: PptxElement) => Partial<PptxElement>,
	): void {
		const element = this.selectedElement();
		if (!element || !isTextElement(element)) {
			return;
		}
		const target = () => this.selectedElement()?.id;
		if (deferWhileComposing(target, () => this.patchWholeBox(stylePatch, wholeBox))) {
			return;
		}
		const snapshot = this.inlineEditing?.readInlineSnapshot();
		if (snapshot?.elementId === element.id && snapshot.textSegments) {
			this.patch(stylePatch);
			return;
		}
		const patch = liveTextFormatPatch(element, wholeBox(element));
		updateTextSelection(this.editor, this.slideIndex(), element, patch);
	}
	/** Clear character formatting (bold/italic/underline/strikethrough) on the selection. */
	protected clearFormatting(): void {
		this.patch({ bold: false, italic: false, underline: false, strikethrough: false });
	}

	private patch(patch: Parameters<typeof patchTextStyle>[3]): void {
		patchTextStyle(
			this.editor,
			this.slideIndex(),
			this.selectedElement(),
			patch,
			() => this.inlineEditing?.readInlineSnapshot(),
			(next) => this.inlineEditing?.formatInlineSnapshot(next) ?? false,
		);
	}
}
