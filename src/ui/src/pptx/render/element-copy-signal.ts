/**
 * Whether elements were copied in a viewer of this browser, in this window or another one of the site.
 *
 * A copied chart or picture without text reaches the paste event as a picture only. The elements
 * themselves are read from the clipboard, for which the browser may ask the person; this keeps it
 * from asking about every pasted screenshot. The windows tell each other that there was a copy, and
 * nothing about it.
 *
 * @module render/element-copy-signal
 */
const CHANNEL = 'ooxml-pptx-elements-copied';

let copied = false;

function open(): BroadcastChannel | undefined {
	try {
		return typeof BroadcastChannel === 'undefined' ? undefined : new BroadcastChannel(CHANNEL);
	} catch {
		// An opaque origin, such as a sandboxed frame.
		return undefined;
	}
}

export function signalElementsCopied(): void {
	copied = true;
	const channel = open();
	channel?.postMessage('copied');
	channel?.close();
}

export const wereElementsCopied = (): boolean => copied;

/** Listen to the other windows, and ask them about copies before this one was open. */
export function listenForCopiedElements(): () => void {
	const channel = open();
	if (!channel) return () => undefined;
	channel.onmessage = ({ data }: MessageEvent<unknown>) => {
		if (data === 'copied') copied = true;
		else if (data === 'asked' && copied) channel.postMessage('copied');
	};
	if (!copied) channel.postMessage('asked');
	return () => channel.close();
}
