# AGENTS.md

Guidance for coding agents working in `src/ui`. The root `AGENTS.md` applies as well. `CLAUDE.md` only
imports this file, so edit this one and never fork the two.

- Every element in `src/ui` is a Lit class on `OfficeElement` (`src/ui/src/base.ts`): a `<name>.ts` with `declare`d properties and a `render()` template next to a real `<name>.css` (imported `?raw`, bare `var(--office-x)` tokens), grouped in a folder per kind (`form`, `ribbon`, `menu`, `dialog`, `notices`, `chrome`, `presence`, `smartart`, `chart`, `comments`, `files`, `teams`). Products subclass these elements, so read the "How the elements are built" section of `src/ui/README.md` before changing base behaviour: updates are synchronous, `textContent` of text elements is exact (the formatter runs in strict whitespace mode there), and a constructor never assigns an overridable accessor. `bun run check:elements` (in the `ooxml-ui` suite) checks every element against that contract; fix a new failure, never add it to `src/ui/src/conformance/known-gaps.ts`.

## PowerPoint shared UI

The framework-independent PowerPoint renderer and web components live in
`src/ui/src/pptx` and are published through `ooxml-ui/pptx`. The viewer shared
package is a compatibility facade. DOM-free document operations and tool
schemas live in `src/core/pptx/editor` and `src/core/pptx/automation/schemas`.
The migrated product UI has a separate legacy compiler project; never weaken
the strict shared UI project to accommodate it. See `docs/pptx/dev/shared-migration.md`.
