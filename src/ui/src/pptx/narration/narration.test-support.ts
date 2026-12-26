/** A browser that records and reads back sound, for tests that play the microphone. */

/** Hands over one piece of sound when it stops. */
export class FakeRecorder extends EventTarget {
	static made: FakeRecorder[] = [];
	state: RecordingState = 'inactive';
	constructor() {
		super();
		FakeRecorder.made.push(this);
	}
	start(): void {
		this.state = 'recording';
	}
	pause(): void {
		this.state = 'paused';
	}
	resume(): void {
		this.state = 'recording';
	}
	stop(): void {
		this.state = 'inactive';
		const data = new Blob(['webm']);
		this.dispatchEvent(Object.assign(new Event('dataavailable'), { data }));
		this.dispatchEvent(new Event('stop'));
	}
}

/** What the browser reads back: `seconds` of sound in which every sample is `level`. */
export const decoded = (seconds: number, level: number) => ({
	length: seconds * 100,
	sampleRate: 100,
	numberOfChannels: 1,
	getChannelData: () => new Float32Array(seconds * 100).fill(level),
});
