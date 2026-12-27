/**
 * Whether a file name is one of those asked for on the command line: it holds one of the texts in
 * `names`, which are separated by `|` and read as they stand, not as a regular expression. With no
 * text every name is.
 */
export function nameFilter(names = ''): (name: string) => boolean {
	const parts = names.split('|');
	return (name) => parts.some((part) => name.includes(part));
}
