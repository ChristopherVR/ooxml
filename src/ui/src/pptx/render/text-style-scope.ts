// Compatibility exports: paragraph and run editing belongs to PowerPoint core.
// Named, not `export *`: a star re-export of an external module inside the bundle becomes a
// runtime namespace copy that keeps every `ooxml-ui/pptx` export reachable for a host bundler.
export {
	applyToSelectedParagraphs,
	BODY_TEXT_STYLE_KEYS,
	coversEveryParagraph,
	isBodyTextStyleKey,
	overrideParagraphIndents,
	overrideParagraphProperties,
	overrideSelectedParagraphIndents,
	paragraphOverridePatch,
	paragraphPropertiesFromBody,
	reconcileDecorationFlags,
	splitParagraphUpdate,
	splitTextStyleUpdate,
	withExclusiveLineSpacing,
} from 'ooxml-core/pptx/editor/render/text-style-scope';
export type {
	ParagraphLevelPatch,
	ParagraphRange,
	TextStyleUpdateSplit,
} from 'ooxml-core/pptx/editor/render/text-style-scope';
