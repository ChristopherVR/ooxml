// `ooxml-ui/docx/editor`: `<docx-editor>` without its collaboration stack (Yjs, the ProseMirror
// collaboration bindings and `ooxml-core/collab`), for hosts that would rather not download it
// for a document nobody shares. The `collaboration` property loads the stack by itself before it
// joins a room; a host that calls `startCollaboration` or `startYjsCollaboration` awaits
// `prepareDocxCollaboration()` first. Everything else, types included, is in `ooxml-ui/docx`,
// whose editor is this one with the stack loaded up front.
export { DocxEditorElement, registerDocxEditor } from './component';
export { prepareDocxCollaboration } from './collaboration-loader';
