// The macro Worker (`ooxml-core/vba/worker`): it imports only the VBA interpreter and the run
// protocol. Loaded as a Worker, it starts at once and talks over its own scope; a Worker named
// `ooxml-vba-port` (the sandboxed host of `ooxml-ui/vba/host`) waits for the MessagePort the page
// hands it and talks over that instead. `ooxml-core/vba/worker-source` is this module as text.
import { startVbaWorker, type VbaWorkerEndpoint } from './session';

export { startVbaWorker, type VbaWorkerEndpoint };

/** The Worker name that makes the module wait for a MessagePort. */
export const VBA_PORT_WORKER_NAME = 'ooxml-vba-port';

interface PortHandoff {
	readonly data: unknown;
	readonly ports: readonly VbaWorkerEndpoint[];
}

interface WorkerScope {
	readonly name: string;
	addEventListener(type: 'message', listener: (event: PortHandoff) => void): void;
	removeEventListener(type: 'message', listener: (event: PortHandoff) => void): void;
}

const scope = globalThis as unknown as Partial<WorkerScope> & Partial<VbaWorkerEndpoint>;
const WorkerGlobal = (globalThis as { WorkerGlobalScope?: abstract new () => unknown })
	.WorkerGlobalScope;

if (WorkerGlobal !== undefined && scope instanceof WorkerGlobal) {
	if (scope.name === VBA_PORT_WORKER_NAME) {
		const handoff = (event: PortHandoff): void => {
			const port = event.ports[0];
			const data = event.data as { type?: unknown } | null;
			if (!port || data?.type !== VBA_PORT_WORKER_NAME) return;
			scope.removeEventListener?.('message', handoff);
			startVbaWorker(port);
		};
		scope.addEventListener?.('message', handoff);
	} else startVbaWorker(scope as VbaWorkerEndpoint);
}
