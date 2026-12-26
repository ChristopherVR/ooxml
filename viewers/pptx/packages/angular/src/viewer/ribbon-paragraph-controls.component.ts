import {
	ChangeDetectionStrategy,
	Component,
	CUSTOM_ELEMENTS_SCHEMA,
	computed,
	inject,
	input,
} from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import {
	elementBulletKind,
	deferWhileComposing,
	getInlineEditorSelectionResult,
	homeGalleryApply,
	homeGalleryControls,
	paragraphHomeAction,
	paragraphHomeControls,
	paragraphHomeFormat,
	planGalleryFanOut,
	selectionBulletKind,
	steppedParagraphIndent,
	withHomeGalleries,
} from 'ooxml-ui/pptx';
import type { RibbonHomeRequestEvent } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { hasTextProperties } from 'pptx-viewer-core';

import { EditorStateService } from './editor-state.service';
import { ListConversionScopeService } from './list-conversion-scope.service';
import { injectLiveParagraphStyle } from './live-paragraph-style';
import { LoadContentService } from './load-content.service';
/**
 * ribbon-paragraph-controls.component.ts: the ribbon's reusable Paragraph
 * control group (bullets and numbering with their libraries, indent, alignment,
 * line spacing, text direction and columns), shared by the Home and Text tabs.
 * A thin adapter around `pptx-ui-ribbon-home-paragraph`: it reflects the
 * selection into the element and runs each typed intent through the editor.
 */
import { dispatchGalleryResult, galleryContextFor } from './ribbon-gallery-helpers';
import { homeLanguage, homeTranslator } from './ribbon-home-lang';
import { injectMixedHome } from './ribbon-home-mixed';
import {
	isTextElement,
	patchTextStyle,
	textStyleOf,
	updateTextSelection,
} from './ribbon-text-helpers';
import { TableSelectionService } from './table-selection.service';
import { ViewerCanvasEditingService } from './viewer-canvas-editing.service';
import { ViewerThemeGalleryService } from './viewer-theme-gallery.service';

@Component({
	selector: 'pptx-ribbon-paragraph-controls',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	host: { class: 'contents' },
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<pptx-ui-ribbon-home-paragraph
		[state]="paragraphView()"
		(home-request)="paragraphRequest($event)"
	/>`,
})
export class RibbonParagraphControlsComponent {
	private readonly editor = inject(EditorStateService);
	private readonly inlineEditing = inject(ViewerCanvasEditingService, { optional: true });
	private readonly translation = inject(TranslateService, { optional: true });
	private readonly loader = inject(LoadContentService, { optional: true });
	private readonly themes = inject(ViewerThemeGalleryService, { optional: true });
	private readonly listScope = inject(ListConversionScopeService, { optional: true });
	private readonly tableSelection = inject(TableSelectionService, { optional: true });
	private readonly language = homeLanguage(this.translation);
	private readonly showMixed = injectMixedHome(() => this.slideIndex());

	readonly slideIndex = input<number>(0);
	readonly selectedElement = input<PptxElement | null>(null);
	readonly canEdit = input<boolean>(false);

	protected isText(): boolean {
		return isTextElement(this.selectedElement());
	}

	/** Current text style of the selection (for active-state highlighting). */
	protected readonly curStyle = computed(() => textStyleOf(this.selectedElement()));
	/** The paragraphs being edited, or all of them. */
	private readonly paragraphStyle = injectLiveParagraphStyle(() => this.selectedElement());
	protected readonly listKind = computed(() => {
		const element = this.selectedElement();
		return element ? elementBulletKind(element) : 'none';
	});

	/**
	 * Toggle the paragraph list style (bullet / numbered) off when already set. `mixed`: some
	 * selected elements have this list already, and the others get it too.
	 */
	protected toggleList(kind: 'bullet' | 'numbered', mixed = false): void {
		if (!this.canEdit()) {
			return;
		}
		const element = this.selectedElement();
		if (!element || !hasTextProperties(element)) {
			return;
		}
		// The list kind is unknown until an IME has finished its characters.
		const target = () => this.selectedElement()?.id;
		if (deferWhileComposing(target, () => this.toggleList(kind, mixed))) {
			return;
		}
		const result = getInlineEditorSelectionResult(element.textSegments, { preserveCaret: true });
		if (
			result.kind !== 'supported' ||
			(result.snapshot && result.snapshot.elementId !== element.id)
		) {
			return;
		}
		const current = selectionBulletKind(element, result.selection, result.snapshot?.textSegments);
		this.patch({ listType: current === kind && !mixed ? 'none' : kind });
	}
	/** State for the shared Paragraph strip: lists, indent, alignment, spacing, direction, columns. */
	protected paragraphView() {
		const style = this.paragraphStyle() ?? this.curStyle() ?? undefined;
		const enabled = this.canEdit() && this.isText();
		const controls = this.showMixed(
			paragraphHomeControls({
				enabled,
				list: this.listKind() as 'bullet' | 'numbered' | 'none',
				...paragraphHomeFormat(style),
			}),
		);
		// Align Text also anchors the text of table cells, so a table keeps its galleries available.
		const galleries = this.canEdit() && (this.isText() || this.selectedElement()?.type === 'table');
		return {
			controls: withHomeGalleries(
				controls,
				homeGalleryControls('paragraph', this.galleryContext(), galleries),
				galleries,
			),
			translate: homeTranslator(this.translation, this.language, ['paragraph']),
		};
	}
	private galleryContext() {
		return galleryContextFor(this.selectedElement(), this.loader, this.tableSelection?.selection());
	}
	protected paragraphRequest(event: Event): void {
		const { id, value, mixed } = (event as RibbonHomeRequestEvent).detail;
		if (id === 'home.paragraph.bullets' || id === 'home.paragraph.numbering') {
			if (value === undefined) {
				this.toggleList(id === 'home.paragraph.bullets' ? 'bullet' : 'numbered', mixed);
			} else {
				this.pickList(id, String(value));
			}
			return;
		}
		if (id === 'home.paragraph.alignText' || id === 'home.paragraph.convertToSmartArt') {
			dispatchGalleryResult(
				value === undefined
					? null
					: (homeGalleryApply('paragraph', id, String(value), this.galleryContext()) ?? null),
				{ editor: this.editor, slideIndex: this.slideIndex(), themes: this.themes },
			);
			return;
		}
		if (id === 'home.paragraph.lineSpacing') {
			this.patch({ lineSpacing: Number(value) });
			return;
		}
		if (id === 'home.paragraph.textDirection') {
			this.patch({ textDirection: String(value) as 'horizontal' });
			return;
		}
		if (id === 'home.paragraph.columns') {
			this.patch({ columnCount: Number(value) });
			return;
		}
		const action = paragraphHomeAction(id);
		if (action?.kind === 'indent') {
			this.changeIndent(action.delta);
		} else if (action?.kind === 'align') {
			this.setAlign(action.align);
		}
	}
	/** A tile of the Bullet or Numbering library, for every selected element. */
	private pickList(id: string, item: string): void {
		const element = this.selectedElement();
		const result = homeGalleryApply('paragraph', id, item, this.galleryContext());
		if (element && result?.kind === 'element') {
			const slideIndex = this.slideIndex();
			updateTextSelection(this.editor, slideIndex, element, result.patch, planGalleryFanOut);
		}
	}
	/** Step the paragraph left-indent by `deltaPx` (clamped at 0). */
	protected changeIndent(deltaPx: number): void {
		this.patch(
			steppedParagraphIndent(this.selectedElement(), deltaPx, this.curStyle() ?? undefined),
		);
	}
	protected setAlign(align: 'left' | 'center' | 'right' | 'justify'): void {
		this.patch({ align });
	}
	private patch(patch: Parameters<typeof patchTextStyle>[3]): void {
		patchTextStyle(
			this.editor,
			this.slideIndex(),
			this.selectedElement(),
			patch,
			() => this.inlineEditing?.readInlineSnapshot(),
			(next) => this.inlineEditing?.formatInlineSnapshot(next) ?? false,
			this.listScope?.options(),
		);
	}
}
