import { describe, expect, it } from 'vitest';
import { createEstimatedMeasurer } from './estimated-measurer';

const measurer = createEstimatedMeasurer();
const size = 16;

describe('the estimated measurer', () => {
	it('measures right-to-left text in a font without measurements as Arial', () => {
		// Word draws f8eeda63's B Nazanin, a font it lacks, in Arial (ArialMT in its PDF): its Persian
		// letters average 0.38 em there, where the 0.6 em formula ran the document onto a fourth page.
		const font = { family: 'B Nazanin', sizePx: size, complexScript: true };
		const arial = { family: 'Arial', sizePx: size };
		// Latin text takes Arial's own advances, the letters they lack Arial's average width.
		expect(measurer.widthOf('Hi', font)).toBeCloseTo(measurer.widthOf('Hi', arial), 6);
		expect(measurer.widthOf('سلام', font)).toBeCloseTo(4 * (904 / 2048) * size, 6);
	});

	it('keeps the formula for left-to-right text and for a font Word has', () => {
		const latin = { family: 'B Nazanin', sizePx: size };
		expect(measurer.widthOf('س', latin)).toBeCloseTo(0.6 * size, 6);
		// Times New Roman has its own advances; a letter they lack keeps the formula.
		const times = { family: 'Times New Roman', sizePx: size, complexScript: true };
		expect(measurer.widthOf('س', times)).toBeCloseTo(0.6 * size, 6);
	});

	it("measures a Symbol bullet at Symbol's width", () => {
		const measurer = createEstimatedMeasurer();
		expect(measurer.widthOf('\u2212', { family: 'Symbol', sizePx: 20 })).toBeCloseTo(
			(1124 / 2048) * 20,
			6,
		);
	});
});
