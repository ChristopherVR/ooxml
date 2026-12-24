import { jaCalendar } from './ja/calendar';
import { jaChat } from './ja/chat';
import { jaCore } from './ja/core';
import { jaFiles } from './ja/files';
import { jaSettings } from './ja/settings';
import { jaShell } from './ja/shell';

/**
 * 日本語。 Terms checked against Microsoft's published Japanese terms, 2026-12-24
 * (docs/shared/japanese-korean-terms.md); not read by a native speaker.
 */
export const ja = {
	...jaShell,
	...jaChat,
	...jaCalendar,
	...jaFiles,
	...jaSettings,
	...jaCore,
};
