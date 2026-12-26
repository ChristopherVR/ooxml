/** The loudspeaker of a narration on its slide, as a PNG: files have no picture for a sound. */
const SIZE = 96;

export function narrationIcon(page: Document): string | undefined {
	const canvas = page.createElement('canvas');
	canvas.width = canvas.height = SIZE;
	const context = canvas.getContext('2d');
	if (!context) return undefined;
	context.scale(SIZE / 24, SIZE / 24);
	context.beginPath();
	context.arc(12, 12, 11.5, 0, 2 * Math.PI);
	context.fillStyle = '#ffffff';
	context.fill();
	context.lineWidth = 1;
	context.strokeStyle = context.fillStyle = '#595959';
	context.stroke();
	context.fill(new Path2D('M5.5 9.5h3L12.5 6v12l-4-3.5h-3z'));
	context.lineWidth = 1.5;
	context.lineCap = 'round';
	context.stroke(new Path2D('M15 9.2a4 4 0 0 1 0 5.6M17 7a7 7 0 0 1 0 10'));
	return canvas.toDataURL('image/png');
}
