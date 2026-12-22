// The code that mends connectors (repair-lines.ts), which only a drawing with connectors needs. It
// is fetched beside the work of a binding: sharing never waits for it.
import type { repairConnectors } from './repair-lines';

let repair: typeof repairConnectors | undefined;
/** What mends connectors, once its code is there. */
export const connectorRepair = (): typeof repairConnectors | undefined => repair;
export async function loadConnectorRepair(): Promise<void> {
	repair = (await import('./on-demand')).repairConnectors;
}
