import { describe, expect, it } from 'vitest';
import { formatMeetingTimes, formatWhen } from './base';

describe('meeting time labels', () => {
	it('shows the different offsets across a half-hour clock change', () => {
		expect(
			formatMeetingTimes(
				Date.parse('2026-04-04T14:45:00Z'),
				Date.parse('2026-04-04T15:15:00Z'),
				'en',
				'Australia/Lord_Howe',
			),
		).toEqual(['1:45 AM GMT+11', '1:45 AM GMT+10:30']);
	});

	it('adds the end date when the meeting crosses midnight in the selected zone', () => {
		const start = Date.parse('2026-10-16T03:30:00Z');
		const end = Date.parse('2026-10-16T04:30:00Z');
		expect(formatWhen(start, end, 'en', 'America/New_York')).toBe(
			'Thu, Oct 15, 11:30 PM - Oct 16, 12:30 AM',
		);
	});
});
