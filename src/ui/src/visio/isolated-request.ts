/** What a one-request worker says when it runs too long or cannot run. */
export interface IsolatedMessages {
	timeout: string;
	failed: string;
}

/**
 * One request to a worker of its own, which is stopped when it answered or after 20 seconds, so
 * work over a drawing from an unknown source never holds the page.
 */
export function requestIsolated<Response>(
	worker: Worker,
	request: unknown,
	messages: IsolatedMessages,
): Promise<Response> {
	return new Promise((resolve, reject) => {
		const finish = () => {
			clearTimeout(timer);
			worker.terminate();
		};
		const timer = setTimeout(() => {
			finish();
			reject(new Error(messages.timeout));
		}, 20_000);
		worker.onerror = (event) => {
			event.preventDefault();
			finish();
			reject(new Error(messages.failed));
		};
		worker.onmessage = ({ data }: MessageEvent<Response>) => {
			finish();
			resolve(data);
		};
		try {
			worker.postMessage(request);
		} catch (error) {
			finish();
			reject(error);
		}
	});
}
