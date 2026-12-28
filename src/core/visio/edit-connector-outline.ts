import type { VisioOutline } from './connector-outline';
import { stencilConnectorRoute, isStencilConnector } from './edit-stencil-connector';
import type { VisioEdit } from './edit-commands';
import { loadOnDemand } from './load-on-demand';
import type { VisioMatrix } from './model';
import type { VisioPackage } from './package';
import type { MasterTemplate } from './edit-text-instance';

// A straight connector glued to a whole shape ends on what the shape draws. The code that reads
// that is loaded only for a drawing with such a connector.

/** The drawn paths of a shape and its members, for a shape that lies at `transform` on the page. */
export type OutlineReader = (shape: Element, transform: VisioMatrix) => VisioOutline[];
const readers = new WeakMap<Element, OutlineReader>();

/** What a glued shape of this page draws, or undefined when its page was not prepared. */
export const drawnOutlines = (
	root: Element,
	shape: Element | undefined,
	transform: VisioMatrix,
): VisioOutline[] | undefined => shape && readers.get(root)?.(shape, transform);

const drawsStraight = (command: VisioEdit): boolean =>
	command.type === 'paste-shapes' ||
	(command.type === 'set-connector-route' && command.route === 'straight');

/** Prepare the pages on which this edit may lay a straight stencil connector out. */
export async function registerOutlines(
	pkg: VisioPackage,
	roots: ReadonlyMap<string, Element>,
	commands: readonly VisioEdit[],
	template: MasterTemplate,
	check: () => void,
): Promise<void> {
	const pages = [...roots].filter(
		([pageId, root]) =>
			commands.some(
				(command) => 'pageId' in command && command.pageId === pageId && drawsStraight(command),
			) ||
			Array.from(root.getElementsByTagName('Shape')).some(
				(shape) => isStencilConnector(shape) && stencilConnectorRoute(shape) === 'straight',
			),
	);
	if (!pages.length) return;
	const { outlineReaders } = await loadOnDemand();
	for (const [root, reader] of await outlineReaders(pkg, pages, template, check))
		readers.set(root, reader);
}
