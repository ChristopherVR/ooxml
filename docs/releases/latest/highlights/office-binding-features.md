---
title: Share, theme and assistant building blocks for your own app
product: suite
date: 2026-12-18
---

`ooxml-ui` has three new sets of building blocks for apps that embed several Office editors, for React,
Vue, Solid, Angular, Svelte and plain JavaScript:

- **Collaboration** (`ooxml-ui/bindings/collaboration`): connection status, people and role as reactive
  state, with `join` and `leave` for your own Share button. A `collaboration` prop always wins.
- **Defaults** (`ooxml-ui/bindings/defaults`): one provider of theme, colours and locale that product
  components can take their unset props from, live and without remounting an editor.
- **Assistant** (`ooxml-ui/bindings/assistant`): your own AI assistant reads and edits the mounted editors.
  Each edit waits until a person approves it, and the package itself sends nothing anywhere. An
  approved edit reopens the document, so its undo history starts over.

Learn more: [Embedding the editors](../../../shared/embedding.md)
