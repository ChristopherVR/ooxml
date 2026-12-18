// Who set an editor's `collaboration` property, kept on the element beside it. An editor whose Share
// dialog shares through that property (Word) looks the same as one whose host set the prop, and a
// `join` writes it too. Shared symbols, because the editor and this kit are separate bundles.
/** The options a `join` set, so every controller tells them from the prop. */
export const JOINED: unique symbol = Symbol.for('ooxml-ui.joined-collaboration') as never;
/** The options the editor's own Share dialog set. */
export const SHARED: unique symbol = Symbol.for('ooxml-ui.shared-collaboration') as never;

export interface CollaborationMarks {
	[JOINED]?: object;
	[SHARED]?: object;
}
