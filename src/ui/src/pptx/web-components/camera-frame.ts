/** Fit the picture of a camera into the frame of a Cameo. */

/** The difference between two shapes that nobody sees. */
const CLOSE = 0.02;
const FRAMES_PER_SECOND = 30;

/** Read a playing video as a picture. */
export function videoPicture(video: HTMLVideoElement): string | undefined {
	if (!video.videoWidth) return undefined;
	const canvas = video.ownerDocument.createElement('canvas');
	canvas.width = video.videoWidth;
	canvas.height = video.videoHeight;
	const context = canvas.getContext('2d');
	context?.drawImage(video, 0, 0);
	return context ? canvas.toDataURL('image/png') : undefined;
}

/**
 * The stream itself where the browser cut the picture to `ratio` as asked, or else a stream with the
 * middle of the picture and the sound. Its drawing ends with the camera.
 */
export async function framedCamera(
	stream: MediaStream,
	ratio: number,
	doc: Document,
): Promise<MediaStream> {
	const video = doc.createElement('video');
	video.muted = true;
	video.playsInline = true;
	video.srcObject = stream;
	await video.play();
	const { videoWidth, videoHeight } = video;
	if (!videoHeight || Math.abs(videoWidth / videoHeight / ratio - 1) < CLOSE) {
		video.srcObject = null;
		return stream;
	}
	const width = Math.min(videoWidth, videoHeight * ratio);
	const height = Math.min(videoHeight, videoWidth / ratio);
	const canvas = doc.createElement('canvas');
	// Encoders want even sides.
	canvas.width = Math.max(2, Math.round(width / 2) * 2);
	canvas.height = Math.max(2, Math.round(height / 2) * 2);
	const context = canvas.getContext('2d')!;
	const draw = () =>
		context.drawImage(
			video,
			...([(videoWidth - width) / 2, (videoHeight - height) / 2, width, height] as const),
			...([0, 0, canvas.width, canvas.height] as const),
		);
	draw();
	const framed = canvas.captureStream(FRAMES_PER_SECOND);
	const timer = setInterval(() => {
		if (stream.getVideoTracks().some((track) => track.readyState === 'live')) {
			draw();
			return;
		}
		clearInterval(timer);
		video.srcObject = null;
		// A camera that went away ends the recording as well.
		for (const track of framed.getTracks()) track.stop();
	}, 1000 / FRAMES_PER_SECOND);
	for (const track of stream.getAudioTracks()) framed.addTrack(track);
	return framed;
}
