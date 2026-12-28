import type { VisioEdit } from './edit-commands';
import { loadOnDemand } from './load-on-demand';
import { attribute } from './sheet';

// The code that finds a connector's way and writes it. It is loaded with the first edit of a page
// that has a connector, or of a command that may bring one.

let code: Awaited<ReturnType<typeof loadOnDemand>> | undefined;

/** Commands that bring no connector to a page without one. A command that is not named here may. */
const WITHOUT_LINES =
	/^(create-(rectangle|ellipse|text-box)|(move|resize|rotate|flip|delete|reorder)-shape|(format|replace)-.+|set-shape-.+)$/;

const hasLine = (root: Element): boolean =>
	root.getElementsByTagName('Connect').length > 0 ||
	Array.from(root.getElementsByTagName('Cell')).some((cell) => attribute(cell, 'N') === 'BeginX');

/** Load the routing code when the edit of these pages may lay a connector out. */
export async function prepareRouting(
	roots: Iterable<Element>,
	commands: readonly VisioEdit[],
): Promise<void> {
	if (code) return;
	if (commands.some(({ type }) => !WITHOUT_LINES.test(type)) || [...roots].some(hasLine))
		code = await loadOnDemand();
}

export const hasRouting = (): boolean => !!code;

/** The routing code. A route without `prepareRouting` before it is a mistake here, not a refusal. */
export function routing(): NonNullable<typeof code> {
	if (!code) throw new Error('The code that routes connectors is not loaded.');
	return code;
}
