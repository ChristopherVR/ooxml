/** The one or two letters of an avatar without a picture; free of any element, for stored profiles. */
export const initialsOf = (name: string): string => {
	const parts = name.trim().split(/\s+/).filter(Boolean);
	if (parts.length === 0) return '?';
	const first = [...(parts[0] ?? '')][0] ?? '?';
	const last = parts.length > 1 ? ([...(parts[parts.length - 1] ?? '')][0] ?? '') : '';
	return (first + last).toUpperCase();
};
