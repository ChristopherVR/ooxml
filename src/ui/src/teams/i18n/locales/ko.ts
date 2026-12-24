import { koCalendar } from './ko/calendar';
import { koChat } from './ko/chat';
import { koCore } from './ko/core';
import { koFiles } from './ko/files';
import { koSettings } from './ko/settings';
import { koShell } from './ko/shell';

/**
 * 한국어. Terms checked against Microsoft's published Korean terms, 2026-12-24
 * (docs/shared/japanese-korean-terms.md); not read by a native speaker.
 */
export const ko = {
	...koShell,
	...koChat,
	...koCalendar,
	...koFiles,
	...koSettings,
	...koCore,
};
