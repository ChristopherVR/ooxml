/**
 * A headless object model over the PowerPoint editing commands: a script queues calls on
 * `context.presentation`, and `context.sync()` runs them as one undoable change. Its members are
 * named as in the public documentation of the PowerPoint JavaScript API; the code is our own.
 * See `docs/pptx/packages/object-model.md`.
 */
export * from './enums';
export { PowerPointApiError, type PowerPointErrorCode } from './errors';
export { DEFAULT_OBJECT_MODEL_LIMITS, type ObjectModelLimits } from './limits';
export { PresentationSession, runPowerPoint, type PresentationSessionOptions } from './session';
export type { RequestContext } from './request-context';
export { createPowerPointApi, type PowerPointApi, type PowerPointHost } from './powerpoint-api';
export { objectModelTool } from './automation-tool';
export type { ClientObject } from './runtime/client-object';
export type { ClientCollection } from './runtime/collection';
export type { ClientResult } from './runtime/client-result';
export type { InsertSlideOptions } from './model/insert-slides';
export type {
	CustomXmlPart,
	CustomXmlPartCollection,
	CustomXmlPartScopedCollection,
	Tag,
	TagCollection,
} from './api/attached';
export type { DocumentProperties, Presentation } from './api/presentation';
export type { Adjustments } from './api/adjustments';
export type { ShapeGroup, ShapeScopedCollection } from './api/groups';
export type {
	Hyperlink,
	HyperlinkAddOptions,
	HyperlinkCollection,
	HyperlinkScopedCollection,
} from './api/hyperlinks';
export type { Shape, ShapeCollection } from './api/shapes';
export type { ShapeAddOptions, TableAddOptions } from './model/add-options';
export type {
	AddSlideOptions,
	Slide,
	SlideCollection,
	SlideLayout,
	SlideLayoutCollection,
	SlideMaster,
	SlideMasterCollection,
} from './api/slides';
export type { Table, TableCell, TableCellCollection } from './api/tables';
export type { TableCellBorder, TableCellBorders, TableCellMargins } from './api/table-lines';
export type {
	BulletFormat,
	ParagraphFormat,
	ShapeFill,
	ShapeFont,
	ShapeLineFormat,
	TextRange,
} from './api/text';
export type { TextFrame } from './api/text-frame';
