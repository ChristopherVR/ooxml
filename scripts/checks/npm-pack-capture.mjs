/** JSON packing lists every shipped file; keep a bounded buffer above Node's 1 MiB default. */
export function npmPackCapture(args) {
	return args[0] === 'pack' && args.includes('--json') ? { maxBuffer: 16 * 1024 * 1024 } : {};
}
