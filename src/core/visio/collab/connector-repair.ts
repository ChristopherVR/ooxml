// The code that mends connectors (repair-lines.ts), which only a drawing with connectors needs. It
// is fetched beside the work of a binding. Comments and recordset links use the same chunk.
let loaded: typeof import('./on-demand') | undefined;

/** What merges comments, once its code is there. */
export const commentMerging = () => loaded?.comments;
/** What merges data links, once its code is there. */
export const dataLinkMerging = () => loaded?.dataLinks;

/** What mends connectors, once its code is there. */
export const connectorRepair = () => loaded?.repairConnectors;
export async function loadConnectorRepair(): Promise<void> {
	loaded = await import('./on-demand');
}
