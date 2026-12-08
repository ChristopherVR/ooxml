export function summarize(samples) {
	const sorted = [...samples].sort((a, b) => a - b);
	if (!sorted.length) throw new RangeError('Expected at least one timing sample');
	const round = (value) => Number(value.toFixed(2));
	return {
		median: round(
			(sorted[Math.floor((sorted.length - 1) / 2)] + sorted[Math.floor(sorted.length / 2)]) / 2,
		),
		min: round(sorted[0]),
		max: round(sorted.at(-1)),
	};
}

export async function time(operation, samples) {
	if (!samples) return await operation();
	const cpuStart = process.cpuUsage();
	const start = performance.now();
	const result = await operation();
	const wallMs = performance.now() - start;
	const cpu = process.cpuUsage(cpuStart);
	samples.push({ wallMs, cpuMs: (cpu.user + cpu.system) / 1000 });
	return result;
}

export function summarizeTimings(measurements) {
	return Object.fromEntries(
		Object.entries(measurements).map(([name, samples]) => [
			name,
			{
				wallMs: summarize(samples.map((sample) => sample.wallMs)),
				cpuMs: summarize(samples.map((sample) => sample.cpuMs)),
			},
		]),
	);
}
