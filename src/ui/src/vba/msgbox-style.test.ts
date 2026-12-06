import { describe, expect, it } from 'vitest';
import { VbMsgBoxResult, VbMsgBoxStyle as S, vbaMsgBoxLayout } from './msgbox-style';

const labels = (style: number) => vbaMsgBoxLayout(style).buttons.map((b) => b.label);
const results = (style: number) => vbaMsgBoxLayout(style).buttons.map((b) => b.result);

describe('vbaMsgBoxLayout', () => {
	it('decodes every button set with VBA return values', () => {
		expect(labels(S.vbOKOnly)).toEqual(['ok']);
		expect(labels(S.vbOKCancel)).toEqual(['ok', 'cancel']);
		expect(labels(S.vbAbortRetryIgnore)).toEqual(['abort', 'retry', 'ignore']);
		expect(labels(S.vbYesNoCancel)).toEqual(['yes', 'no', 'cancel']);
		expect(labels(S.vbYesNo)).toEqual(['yes', 'no']);
		expect(labels(S.vbRetryCancel)).toEqual(['retry', 'cancel']);
		expect(results(S.vbAbortRetryIgnore)).toEqual([3, 4, 5]);
		expect(results(S.vbYesNoCancel)).toEqual([6, 7, 2]);
		expect(VbMsgBoxResult).toEqual({
			vbOK: 1,
			vbCancel: 2,
			vbAbort: 3,
			vbRetry: 4,
			vbIgnore: 5,
			vbYes: 6,
			vbNo: 7,
		});
		expect(labels(9)).toEqual(['ok']);
	});

	it('decodes icons, the default button and Escape', () => {
		expect(vbaMsgBoxLayout(S.vbCritical).icon).toBe('critical');
		expect(vbaMsgBoxLayout(S.vbQuestion).icon).toBe('question');
		expect(vbaMsgBoxLayout(S.vbExclamation).icon).toBe('exclamation');
		expect(vbaMsgBoxLayout(S.vbInformation).icon).toBe('information');
		expect(vbaMsgBoxLayout(0).icon).toBeNull();
		expect(vbaMsgBoxLayout(S.vbYesNoCancel + S.vbDefaultButton3).defaultIndex).toBe(2);
		expect(vbaMsgBoxLayout(S.vbYesNo + S.vbDefaultButton2).defaultIndex).toBe(1);
		// A default past the last button falls back to the first, as the Windows message box does.
		expect(vbaMsgBoxLayout(S.vbYesNo + S.vbDefaultButton4).defaultIndex).toBe(0);
		expect(vbaMsgBoxLayout(S.vbOKOnly).escapeResult).toBe(1);
		expect(vbaMsgBoxLayout(S.vbOKCancel).escapeResult).toBe(2);
		expect(vbaMsgBoxLayout(S.vbYesNo).escapeResult).toBeNull();
		expect(vbaMsgBoxLayout(S.vbAbortRetryIgnore).escapeResult).toBeNull();
		const flags = vbaMsgBoxLayout(
			S.vbMsgBoxRight + S.vbMsgBoxRtlReading + S.vbMsgBoxHelpButton + S.vbSystemModal,
		);
		expect([flags.alignEnd, flags.rtl, flags.helpRequested]).toEqual([true, true, true]);
		expect(vbaMsgBoxLayout(Number.NaN).buttons).toHaveLength(1);
		expect(vbaMsgBoxLayout(4.9).buttons).toHaveLength(2);
	});
});
