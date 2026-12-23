import { createLiveFont } from 'ooxml-ui/pptx';
import type { HomeFont, HomeFontSubject } from 'ooxml-ui/pptx';
import { useState, useSyncExternalStore } from 'react';

/** The font the Home tab shows for `subject`; it follows the caret. */
export function useLiveFont(subject: HomeFontSubject): HomeFont {
	const [font] = useState(createLiveFont);
	const read = () => font.read(subject);
	return useSyncExternalStore(font.subscribe, read, read);
}
