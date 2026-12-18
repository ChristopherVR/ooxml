---
title: Share, theme and assistant building blocks for your own app
product: suite
date: 2026-12-18
---

`ooxml-ui` has three new sets of building blocks for apps that embed several Office editors. They work with React, Vue, Solid, Angular, Svelte and plain JavaScript, and each one is optional: an editor works the same without them.

- **Collaboration** (`ooxml-ui/bindings/collaboration`): the room's status, people and role as reactive state, with `join` and `leave` for your own Share button. `leave` also ends a room that the person started in the Share dialog. A `collaboration` prop always wins. The viewers' hooks are `useWordCollaboration`, `useExcelCollaboration` and `useVisioCollaboration`.
- **Defaults** (`ooxml-ui/bindings/defaults`): one provider of theme, colours and locale that product components take their unset props from, live and without remounting an editor.
- **Assistant** (`ooxml-ui/bindings/assistant`): your own AI assistant reads and edits the mounted Word, Excel and Visio editors through their document tools. The hooks are `useWordAssistant`, `useExcelAssistant` and `useVisioAssistant`; `useTeamsAssistant` proposes Teams messages, which always wait for approval.

By default every edit waits in `pending` until a person approves it; a host can also choose `auto` or `read-only`. An approved edit changes the open document in place: the file name and storage stay, Save writes back to the same place, and the change events fire (no load event does). Word and Excel keep the selection and scroll position and start the undo history over. Visio keeps the page, zoom and layer visibility, and the edit is one undo step (a drawing with macros starts its history over). Word and Excel refuse an edit while the document is shared in a room. Every product refuses an edit when the document is read-only, changed meanwhile or closed.

The limits: the packages have no chat panel and no model, so you build the chat and make the model's requests. Teams has no join or leave, because a workspace is shared by nature. An editor that a host registers without `replaceContent` gets an approved edit as a document load, so its selection and undo history are lost.

Learn more: [Embedding the editors](../../../shared/embedding.md)
