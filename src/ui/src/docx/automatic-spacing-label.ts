/**
 * The ratio and the stored value of an `Automatic 1.1 lines (264/240)` line-spacing label. Neither
 * run may cross a bracket, so a long label that does not match is refused in linear time.
 */
export const AUTOMATIC_SPACING_LABEL = /^Automatic ([^(]+) lines \(([^)]+)\)$/;
