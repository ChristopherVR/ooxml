/**
 * Asks for the microphone from a dialog before a slide show, the same for a rehearsal and for a
 * narration: what went wrong, and when a second click is needed.
 *
 * @module coach/microphone-request
 */
import { openMicrophone, type Microphone, type MicrophoneFailure } from './microphone';

export interface MicrophoneRequestState {
	failure?: MicrophoneFailure | undefined;
	/** Between a click and the answer about the microphone. */
	isBusy?: boolean;
	/** The microphone is there, and only the click that a full screen needs is missing. */
	isReady?: boolean;
}

export interface MicrophoneRequest {
	/** The microphone, once the show can start; `undefined` when the dialog has to stay. */
	ask(): Promise<Microphone | undefined>;
	/** The dialog closes without a show. */
	drop(): void;
}

export function createMicrophoneRequest(
	view: Window & typeof globalThis,
	isOpen: () => boolean,
	show: (state: MicrophoneRequestState) => void,
	audio?: MediaTrackConstraints,
): MicrophoneRequest {
	let ready: Microphone | undefined;
	return {
		async ask() {
			show({ failure: undefined, isBusy: true });
			const microphone = ready ?? (await openMicrophone(view, audio));
			if (!isOpen()) {
				if (typeof microphone !== 'string') microphone.stop();
				return undefined;
			}
			if (typeof microphone === 'string') {
				show({ failure: microphone, isBusy: false });
				return undefined;
			}
			ready = microphone;
			// Nothing is heard before the show runs, which unmutes it.
			microphone.mute(true);
			microphone.onLost = () => {
				microphone.stop();
				ready = undefined;
				show({ failure: 'noMicrophone', isReady: false });
			};
			// The question about the microphone may have taken longer than a click lets a page go to
			// full screen: then a second one does.
			if (view.navigator.userActivation?.isActive === false) {
				show({ isReady: true, isBusy: false });
				return undefined;
			}
			return microphone;
		},
		drop: () => ready?.stop(),
	};
}
