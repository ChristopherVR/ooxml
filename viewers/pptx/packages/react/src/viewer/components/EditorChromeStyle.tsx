import { EDITOR_CHROME_CSS, observeEditorChromeState } from 'ooxml-ui/pptx';
import { useLayoutEffect, useRef } from 'react';

/** The shared chrome sheet, plus the observer that writes the state attributes it selects on. */
export function EditorChromeStyle() {
	const ref = useRef<HTMLStyleElement>(null);
	useLayoutEffect(() => (ref.current ? observeEditorChromeState(ref.current) : undefined), []);
	return (
		<style ref={ref} data-pptx-editor-styles=''>
			{EDITOR_CHROME_CSS}
		</style>
	);
}
