import { startVbaWorker, type VbaWorkerEndpoint } from '../worker/session';
import type { VbaPageMessage } from './protocol';
import type { VbaWorkerChannel } from './runner';

/** A Worker session on the other end of a MessageChannel, in this thread. */
export function channel(started = { count: 0 }): VbaWorkerChannel {
	started.count++;
	const { port1, port2 } = new MessageChannel();
	startVbaWorker(port2 as unknown as VbaWorkerEndpoint);
	return {
		postMessage: (message: VbaPageMessage) => port1.postMessage(message),
		onMessage(listener) {
			const handler = (event: MessageEvent) => listener(event.data);
			port1.addEventListener('message', handler);
			port1.start();
			return () => port1.removeEventListener('message', handler);
		},
		terminate() {
			port1.close();
			port2.close();
		},
	};
}
