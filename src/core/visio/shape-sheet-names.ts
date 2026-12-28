/**
 * The sections of Visio's ShapeSheet window, in its order, with the top-level cells each shows.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/sections-visio-shapesheet-reference
 */
const TOP_SECTIONS: readonly (readonly [title: string, cells: string])[] = [
	['Shape Transform', 'Width Height Angle PinX PinY FlipX FlipY LocPinX LocPinY ResizeMode'],
	['1-D Endpoints', 'BeginX BeginY EndX EndY'],
	[
		'Page Properties',
		'PageWidth PageHeight PageScale DrawingScale ShdwType ShdwObliqueAngle ShdwScaleFactor ShdwOffsetX ShdwOffsetY DrawingScaleType DrawingSizeType DrawingResizeType InhibitSnap PageLockReplace PageLockDuplicate UIVisibility',
	],
	[
		'Page Layout',
		'PlaceStyle PlaceDepth PlowCode ResizePage DynamicsOff EnableGrid BlockSizeX BlockSizeY AvenueSizeX AvenueSizeY CtrlAsInput LineAdjustFrom LineAdjustTo LineJumpStyle LineJumpCode LineJumpFactorX LineJumpFactorY LineToLineX LineToLineY LineToNodeX LineToNodeY LineRouteExt PageLineJumpDirX PageLineJumpDirY RouteStyle PageShapeSplit AvoidPageBreaks',
	],
	[
		'Print Properties',
		'PageLeftMargin PageRightMargin PageTopMargin PageBottomMargin ScaleX ScaleY PagesX PagesY CenterX CenterY OnPage PrintGrid PrintPageOrientation PaperKind PaperSource',
	],
	[
		'Ruler & Grid',
		'XRulerOrigin YRulerOrigin XRulerDensity YRulerDensity XGridOrigin YGridOrigin XGridDensity YGridDensity XGridSpacing YGridSpacing',
	],
	[
		'Document Properties',
		'OutputFormat LockPreview AddMarkup ViewMarkup PreviewQuality PreviewScope DocLangID DocLockReplace NoCoauth DocLockDuplicatePage',
	],
	[
		'Protection',
		'LockWidth LockHeight LockMoveX LockMoveY LockAspect LockDelete LockBegin LockEnd LockRotate LockCrop LockVtxEdit LockTextEdit LockFormat LockGroup LockCalcWH LockSelect LockCustProp LockFromGroupFormat LockThemeColors LockThemeEffects LockThemeConnectors LockThemeFonts LockThemeIndex LockReplace LockVariation',
	],
	[
		'Miscellaneous',
		'NoObjHandles NoCtlHandles NoAlignBox NonPrinting LangID HideText UpdateAlignBox DynFeedback NoLiveDynamics Calendar ObjType IsDropSource Comment DropOnPageScale LocalizeMerge NoProofing Relationships DefaultTabStop',
	],
	[
		'Group Properties',
		'SelectMode DisplayMode IsTextEditTarget IsSnapTarget IsDropTarget DontMoveChildren',
	],
	[
		'Line Format',
		'LineWeight LineColor LinePattern Rounding BeginArrow EndArrow BeginArrowSize EndArrowSize LineCap LineColorTrans CompoundType',
	],
	[
		'Fill Format',
		'FillForegnd FillBkgnd FillPattern FillForegndTrans FillBkgndTrans ShdwForegnd ShdwPattern ShdwForegndTrans ShapeShdwType ShapeShdwOffsetX ShapeShdwOffsetY ShapeShdwObliqueAngle ShapeShdwScaleFactor ShapeShdwBlur ShapeShdwShow',
	],
	[
		'Additional Effect Properties',
		'ReflectionTrans ReflectionSize ReflectionDist ReflectionBlur GlowColor GlowColorTrans GlowSize SoftEdgesSize SketchSeed SketchEnabled SketchAmount SketchLineWeight SketchLineChange SketchFillChange',
	],
	[
		'Bevel Properties',
		'BevelTopType BevelTopWidth BevelTopHeight BevelBottomType BevelBottomWidth BevelBottomHeight BevelDepthColor BevelDepthSize BevelContourColor BevelContourSize BevelMaterialType BevelLightingType BevelLightingAngle',
	],
	[
		'3-D Rotation Properties',
		'RotationXAngle RotationYAngle RotationZAngle RotationType Perspective DistanceFromGround KeepTextFlat',
	],
	[
		'Gradient Properties',
		'LineGradientDir LineGradientAngle FillGradientDir FillGradientAngle LineGradientEnabled FillGradientEnabled RotateGradientWithShape UseGroupGradient',
	],
	[
		'Quick Style',
		'QuickStyleLineColor QuickStyleFillColor QuickStyleShadowColor QuickStyleFontColor QuickStyleLineMatrix QuickStyleFillMatrix QuickStyleEffectsMatrix QuickStyleFontMatrix QuickStyleType QuickStyleVariation',
	],
	[
		'Theme Properties',
		'ColorSchemeIndex EffectSchemeIndex ConnectorSchemeIndex FontSchemeIndex ThemeIndex VariationColorIndex VariationStyleIndex EmbellishmentIndex',
	],
	[
		'Text Block Format',
		'LeftMargin RightMargin TopMargin BottomMargin TextBkgnd TextBkgndTrans VerticalAlign TextDirection',
	],
	['Text Transform', 'TxtWidth TxtHeight TxtAngle TxtPinX TxtPinY TxtLocPinX TxtLocPinY'],
	['Events', 'TheData TheText EventDblClick EventXFMod EventDrop EventMultiDrop'],
	['Image Properties', 'Contrast Brightness Gamma Blur Sharpen Denoise Transparency'],
	['Foreign Image Info', 'ImgOffsetX ImgOffsetY ImgWidth ImgHeight ClippingPath'],
	['Glue Info', 'BegTrigger EndTrigger GlueType WalkPreference'],
	[
		'Shape Layout',
		'ShapePermeableX ShapePermeableY ShapePermeablePlace ShapeFixedCode ShapePlowCode ShapeRouteStyle ShapePlaceStyle ConFixedCode ConLineJumpCode ConLineJumpStyle ConLineJumpDirX ConLineJumpDirY ShapeSplit ShapeSplittable ConLineRouteExt',
	],
	['Layer Membership', 'LayerMember'],
	['Style Properties', 'EnableLineProps EnableFillProps EnableTextProps HideForApply'],
];

/** The events whose steps run only when the user double-clicks or drops the shape. */
export const VISIO_EVENT_CELLS = ['EventDblClick', 'EventDrop', 'EventMultiDrop'] as const;

export const OTHER_CELLS = 'Other Cells';
/** Section titles in window order. */
export const VISIO_CELL_SECTIONS: readonly string[] = [
	...TOP_SECTIONS.map(([title]) => title),
	OTHER_CELLS,
];
/** Each top-level cell's section and place in it. */
export const VISIO_CELL_PLACES: ReadonlyMap<string, readonly [title: string, order: number]> =
	new Map(
		TOP_SECTIONS.flatMap(([title, cells]) =>
			cells.split(' ').map((name, order) => [name, [title, order]] as const),
		),
	);

/** The window's name for a `Section` of the file; a Geometry section adds its number. */
export const VISIO_SECTION_TITLES: Readonly<Record<string, string>> = {
	User: 'User-defined Cells',
	Property: 'Shape Data',
	Control: 'Controls',
	Geometry: 'Geometry',
	Scratch: 'Scratch',
	Connection: 'Connection Points',
	ConnectionABCD: 'Connection Points',
	Actions: 'Actions',
	ActionTag: 'Action Tags',
	Hyperlink: 'Hyperlinks',
	Character: 'Character',
	Paragraph: 'Paragraph',
	Tabs: 'Tabs',
	Field: 'Text Fields',
	Layer: 'Layers',
	Annotation: 'Annotation',
	Reviewer: 'Reviewer',
	FillGradientDef: 'Fill Gradient Stops',
	LineGradientDef: 'Line Gradient Stops',
	FillGradient: 'Fill Gradient Stops',
	LineGradient: 'Line Gradient Stops',
};
