import {
	applyTextStyleUpdate,
	shouldShowAccessibilitySection,
	formatEditPatch,
	textFontSizePtToPx,
	textFontSizePxToPt,
} from 'ooxml-ui/pptx';
import type { PptxElement, ShapeStyle, TextStyle } from 'pptx-viewer-core';
import { hasShapeProperties, hasTextProperties } from 'pptx-viewer-core';
import React from 'react';

import { SHAPE_PRESETS } from '../../constants';
import { useLiveCharacterStyle } from '../../hooks/useLiveCharacterStyle';
import { useTranslation } from '../../i18n/use-translation';
import { cn, normalizeHexColor } from '../../utils';
import { WebSelect } from '../WebControls';
import { AccessibilityTextSection } from './AccessibilityTextSection';
import { FillStrokeProperties } from './FillStrokeProperties';
import { CARD, HEADING, INPUT } from './inspector-pane-constants';
import { LiveColorInput } from './LiveColorInput';
import { RecentColorsRow } from './RecentColorsRow';
import { TextAdvancedSections } from './TextAdvancedSections';
import { ThemeColorSwatchGrid } from './ThemeColorSwatchGrid';
import { useMixedControls } from './use-mixed-control';

// ---------------------------------------------------------------------------
// Props
// ---------------------------------------------------------------------------

interface ShapeTextPanelsProps {
	selectedElement: PptxElement;
	canEdit: boolean;
	onUpdateElement: (updates: Partial<PptxElement>) => void;
	onUpdateElementStyle: (patch: Partial<ShapeStyle>) => void;
	onUpdateTextStyle: (patch: Partial<TextStyle>) => void;
	/**
	 * The Format pane section drawn; omitted, every panel (the standalone
	 * layout). See `FORMAT_PANEL_SECTIONS` for which panel goes where.
	 */
	part?: ShapeTextPart;
}

/** The Format pane sections these panels fill. */
export type ShapeTextPart =
	| 'shapeType'
	| 'fill'
	| 'outline'
	| 'effects'
	| 'font'
	| 'paragraph'
	| 'altText';

/**
 * The patch a native text colour pick makes on an element: the same style update
 * `onUpdateTextStyle` commits outside inline editing (body and runs), so the
 * drag's shades look like its pick.
 */
function textColorPatch(el: PptxElement, hex: string): Partial<PptxElement> | undefined {
	return hasTextProperties(el)
		? applyTextStyleUpdate(el, { color: hex, colorRef: undefined }, null).patch
		: undefined;
}

// ---------------------------------------------------------------------------
// Component
// ---------------------------------------------------------------------------

export function ShapeTextPanels({
	selectedElement,
	canEdit,
	onUpdateElement,
	onUpdateElementStyle,
	onUpdateTextStyle,
	part,
}: ShapeTextPanelsProps): React.ReactElement {
	const { t } = useTranslation();
	const mixed = useMixedControls();
	const ts = useLiveCharacterStyle(selectedElement);
	const show = (which: ShapeTextPart) => part === undefined || part === which;
	const strokePart = part === 'fill' || part === 'outline' || part === 'effects' ? part : undefined;
	const showFillStroke = part === undefined || strokePart !== undefined;

	return (
		<>
			{/* Shape Type */}
			{show('shapeType') && hasShapeProperties(selectedElement) && (
				<div className={CARD}>
					<div className={HEADING}>{t('pptx.shape.type', 'Shape Type')}</div>
					<WebSelect
						value={selectedElement.shapeType || 'rect'}
						disabled={!canEdit}
						className={cn(INPUT, 'w-full')}
						onChange={(e) =>
							onUpdateElement({
								shapeType: e.target.value,
							} as Partial<PptxElement>)
						}
					>
						{SHAPE_PRESETS.filter((p) => p.type !== 'connector').map((p) => (
							<option key={p.type} value={p.type}>
								{t(p.i18nKey)}
							</option>
						))}
					</WebSelect>
				</div>
			)}

			{/* Fill & Stroke: the full panel (fill MODE, gradient stops, pattern,
			    picture fill, dash/join/cap, effects, quick styles), not just a
			    pair of colour swatches. Vue's FillPanel and Svelte's
			    FillStrokeSection already ship this; React rendered a cut-down
			    card while the complete one sat unreferenced. */}
			{showFillStroke && hasShapeProperties(selectedElement) && (
				<div
					className={CARD}
					data-pptx-fill-stroke={part === undefined || part === 'fill' ? '' : undefined}
					data-pptx-inspector-section={
						part === undefined || part === 'fill' ? 'fill-stroke' : undefined
					}
				>
					{part === undefined && (
						<div className={HEADING}>{t('pptx.shape.fillStroke', 'Fill & Stroke')}</div>
					)}
					<FillStrokeProperties
						part={strokePart}
						selectedElement={selectedElement}
						selectedShapeStyle={selectedElement.shapeStyle}
						selectedShapeType={selectedElement.shapeType}
						canEdit={canEdit}
						onUpdateShapeStyle={onUpdateElementStyle}
						onSetFillColor={(hex, ref) =>
							onUpdateElementStyle({ fillColor: hex, fillMode: 'solid', fillColorRef: ref })
						}
						onSetStrokeColor={(hex, ref) =>
							onUpdateElement(formatEditPatch(selectedElement, { stroke: { color: hex, ref } }))
						}
					/>
				</div>
			)}

			{/* Text Color & Font Size */}
			{show('font') && hasTextProperties(selectedElement) && (
				<div className={CARD} data-pptx-text-card>
					<div className={HEADING}>{t('pptx.text.title', 'Text')}</div>
					<div className='grid grid-cols-2 gap-1.5 text-[11px]'>
						<label className='flex flex-col gap-1'>
							<span className='text-muted-foreground'>Size</span>
							<input
								type='number'
								disabled={!canEdit}
								className={INPUT}
								min={6}
								max={200}
								step='any'
								{...mixed.look('textSize', 'number')}
								value={
									mixed.is('textSize')
										? ''
										: ts?.fontSize !== undefined
											? textFontSizePxToPt(ts.fontSize)
											: 18
								}
								onChange={(e) =>
									onUpdateTextStyle({ fontSize: textFontSizePtToPx(Number(e.target.value)) })
								}
							/>
						</label>
						<label className='flex flex-col gap-1'>
							<span className='text-muted-foreground'>Color</span>
							<LiveColorInput
								disabled={!canEdit}
								aria-label='Text Color'
								{...mixed.look('textColor')}
								value={normalizeHexColor(ts?.color, '#000000')}
								className='w-full h-7 rounded border border-border bg-transparent cursor-pointer'
								onApply={(hex) => onUpdateTextStyle({ color: hex, colorRef: undefined })}
								patch={textColorPatch}
							/>
						</label>
						<div className='col-span-2'>
							<ThemeColorSwatchGrid
								disabled={!canEdit}
								selectedRef={mixed.is('textColor') ? undefined : ts?.colorRef}
								selectedHex={mixed.is('textColor') ? undefined : ts?.color}
								onPick={(c) => onUpdateTextStyle({ color: c.hex, colorRef: c.ref })}
							/>
						</div>
						<div className='col-span-2'>
							<RecentColorsRow
								disabled={!canEdit}
								onCommit={(hex) => onUpdateTextStyle({ color: hex, colorRef: undefined })}
							/>
						</div>
						<div className='flex gap-1 col-span-2'>
							<TextFormatToggle
								label='B'
								control='bold'
								active={Boolean(ts?.bold)}
								disabled={!canEdit}
								onChange={(bold) => onUpdateTextStyle({ bold })}
							/>
							<TextFormatToggle
								label='I'
								control='italic'
								active={Boolean(ts?.italic)}
								disabled={!canEdit}
								italic
								onChange={(value) => onUpdateTextStyle({ italic: value })}
							/>
							<TextFormatToggle
								label='U'
								control='underline'
								active={Boolean(ts?.underline)}
								disabled={!canEdit}
								underline
								onChange={(value) => onUpdateTextStyle({ underline: value })}
							/>
						</div>
					</div>
				</div>
			)}

			{/* Warp / effects / 3D text: gated on the same text-capable check as
			    the card above, so they appear alongside the other text sections. */}
			{(show('font') || show('paragraph')) && (
				<TextAdvancedSections
					selectedElement={selectedElement}
					canEdit={canEdit}
					onUpdateTextStyle={onUpdateTextStyle}
					part={part === 'font' || part === 'paragraph' ? part : undefined}
				/>
			)}

			{/* Accessibility (alt text / title): a picture's own field lives in
			    ImagePropertiesPanel; shared's `shouldShowAccessibilitySection`
			    decides everything else, a plain shape, text box, connector, and
			    every graphic-frame kind (table/chart/smartArt/media/ole), so this
			    stays in sync with the other four bindings without a hard-coded
			    type list here. */}
			{show('altText') && shouldShowAccessibilitySection(selectedElement) && (
				<AccessibilityTextSection
					selectedElement={selectedElement}
					canEdit={canEdit}
					onUpdateElement={onUpdateElement}
				/>
			)}
		</>
	);
}

// ---------------------------------------------------------------------------
// Private sub-component
// ---------------------------------------------------------------------------

interface TextFormatToggleProps {
	label: string;
	/** The format; one the selection disagrees on is half pressed, and a click switches it on. */
	control: 'bold' | 'italic' | 'underline';
	active: boolean;
	disabled: boolean;
	italic?: boolean;
	underline?: boolean;
	onChange: (on: boolean) => void;
}

function TextFormatToggle({
	label,
	control,
	active,
	disabled,
	italic,
	underline,
	onChange,
}: TextFormatToggleProps): React.ReactElement {
	const mixed = useMixedControls();
	const half = mixed.is(control);
	return (
		<button
			type='button'
			{...mixed.look(control, 'select')}
			aria-pressed={half ? 'mixed' : active}
			disabled={disabled}
			className={cn(
				'px-2 py-1 rounded text-[11px] transition-colors max-md:min-w-[44px]! max-md:min-h-[44px]!',
				italic && 'italic',
				underline && 'underline',
				active && !half ? 'bg-primary text-white' : 'bg-muted hover:bg-accent',
				half && 'outline-dashed outline-1 -outline-offset-2',
			)}
			onClick={() => onChange(half || !active)}
		>
			{label}
		</button>
	);
}
