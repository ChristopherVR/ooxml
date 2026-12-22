import { jaCalendar } from './ja/calendar';
import { jaChat } from './ja/chat';
import { jaCore } from './ja/core';
import { jaFiles } from './ja/files';
import { jaSettings } from './ja/settings';
import { jaShell } from './ja/shell';

/** 日本語。 Not reviewed by a native speaker. */
export const ja = {
	...jaShell,
	...jaChat,
	...jaCalendar,
	...jaFiles,
	...jaSettings,
	...jaCore,
};
