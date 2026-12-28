import type { VisioOutline } from './connector-outline';
import type { VisioRoutePoint } from './connector-route';
import type { VisioDrawnEnd } from './edit-stencil-connector-layout';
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
type DrawnEnd = (
	shape: Element,
	transform: VisioMatrix,
	line: Parameters<VisioDrawnEnd>,
) => VisioRoutePoint;
const ends = new WeakMap<Element, DrawnEnd>();

/** Where a line ends on a glued shape of this page, or undefined when its page was not prepared. */
export const drawnEnd = (
	root: Element,
	shape: Element | undefined,
	transform: VisioMatrix,
	line: Parameters<VisioDrawnEnd>,
): VisioRoutePoint | undefined => shape && ends.get(root)?.(shape, transform, line);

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
	const { outlineReaders, visioOutlineEnd } = await loadOnDemand();
	for (const [root, read] of await outlineReaders(pkg, pages, template, check))
		ends.set(root, (shape, transform, line) => visioOutlineEnd(read(shape, transform), ...line));
}
