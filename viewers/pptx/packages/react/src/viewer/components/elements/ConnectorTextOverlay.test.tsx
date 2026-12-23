import type { TextStyle } from 'pptx-viewer-core';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';

import { ConnectorTextOverlay } from './ConnectorTextOverlay';

describe('ConnectorTextOverlay', () => {
	it.each(['url("a;b)c")', 'left;top:0', 'right'])('aligns a label by %s', (align) => {
		const markup = renderToStaticMarkup(
			<ConnectorTextOverlay
				connectorText='Label'
				connectorTextSegments={[{ text: 'Label' }]}
				connectorTextStyle={{ align } as unknown as TextStyle}
			/>,
		);
		expect(markup).toContain(
			`style="pointer-events:none;text-align:${align === 'right' ? 'right' : 'center'}"`,
		);
	});
});
