// What a reader asks of text before (or without) ordering it with `bidi-levels`, kept apart so that
// an entry point which only asks does not load the algorithm.

const CONTROL = /[\u200e\u200f\u061c\u202a-\u202e\u2066-\u2069]/;
const CONTROLS = /[\u200e\u200f\u061c\u202a-\u202e\u2066-\u2069]/g;
const RTL =
	/[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefe\u200f\u202b\u202e\u2067]|[\ud802\ud803\ud83a\ud83b][\udc00-\udfff]/;

/** Whether ordering `text` needs the algorithm at all in a left-to-right paragraph. */
export const needsBidi = (text: string): boolean => RTL.test(text);

/** `text` without the invisible characters that only steer its direction. */
export const withoutBidiControls = (text: string): string =>
	CONTROL.test(text) ? text.replace(CONTROLS, '') : text;
