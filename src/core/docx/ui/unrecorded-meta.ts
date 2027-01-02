/**
 * An edit Word makes without a revision while changes are tracked (a repeating section item added
 * or deleted). Unlike a replay it is still held to the document's protection.
 */
export const UNRECORDED_META = 'dve-unrecorded';
/** An edit Word does not make while changes are tracked (a paragraph joined to a table): refused then. */
export const UNTRACKABLE_META = 'dve-untrackable';
