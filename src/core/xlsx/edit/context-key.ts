// The key under which a session exposes its edit context to entries built apart from the main
// one (for example `ooxml-core/xlsx/links`). A registered symbol, so every bundle agrees on it.
export const EDIT_CONTEXT = Symbol.for('ooxml-core.xlsx.editContext');

/**
 * The key of the session's `redrawPivots` (`pivot-redraw.ts`). A collaboration binding calls it, so
 * its own entry does not have to load the code that lays a report out.
 */
export const REDRAW_PIVOTS = Symbol.for('ooxml-core.xlsx.redrawPivots.v1');
