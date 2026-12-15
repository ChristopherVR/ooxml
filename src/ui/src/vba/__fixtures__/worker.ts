import { MessageChannel } from 'node:worker_threads';
import type { VbaWorkerChannel } from 'ooxml-core/vba/run';
import { startVbaWorker, type VbaWorkerEndpoint } from 'ooxml-core/vba/worker';

/** Run the real Worker protocol over paired ports for editor tests under jsdom. */
export function testVbaWorker(): VbaWorkerChannel {
	const { port1, port2 } = new MessageChannel();
	startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
	return {
		postMessage: (message) => port1.postMessage(message),
		onMessage(listener) {
			port1.on('message', listener);
			return () => { port1.off('message', listener); };
		},
		terminate() {
			port1.close();
			port2.close();
		},
	};
}
