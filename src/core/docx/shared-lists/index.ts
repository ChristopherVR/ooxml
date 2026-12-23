// The lists people make in a document they share, for the editor that shares it. Its own entry
// (`ooxml-core/docx/shared-lists`), loaded with co-authoring: `ooxml-core/docx/ui` goes without.
export { sharedNumbering, withFileLists, type ListSource } from './definition';
export { isRoomListId, withKnownLists, withRoomNumbers, withSavedNumbers } from './numbers';
export { MAX_ROOM_LISTS, WordYjsLists } from './room-lists';
