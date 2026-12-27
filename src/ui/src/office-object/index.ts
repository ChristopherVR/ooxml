// `ooxml-ui/office-object`: Insert > Object and the editing of an embedded Office file, shared by
// Word, Excel and PowerPoint. An entry of its own that each editor loads with the first object, so
// none of their entries grows for it.
export {
	pickOfficeObject,
	type InsertObjectOptions,
	type PickedOfficeObject,
} from './insert-object-dialog';
export {
	editedObject,
	objectPreview,
	type EditedObject,
	type ObjectPreview,
} from './object-preview';
export { fittedObjectSize } from './object-size';
export { openOfficeObject, type OpenOfficeObject } from './open-object';
export { objectText } from './strings';
