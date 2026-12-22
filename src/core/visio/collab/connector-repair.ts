// The code that mends connectors (repair-lines.ts), which only a drawing with connectors needs. It
// is fetched beside the work of a binding: sharing never waits for it. What merges comments
// (comments.ts) comes with it.
import type * as Comments from './comments';
import type { repairConnectors } from './repair-lines';

let comments: typeof Comments | undefined;
/** What merges comments, once its code is there. */
export const commentMerging = (): typeof Comments | undefined => comments;

let repair: typeof repairConnectors | undefined;
/** What mends connectors, once its code is there. */
export const connectorRepair = (): typeof repairConnectors | undefined => repair;
export async function loadConnectorRepair(): Promise<void> {
	const loaded = await import('./on-demand');
	repair = loaded.repairConnectors;
	comments = loaded.comments;
}
