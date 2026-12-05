import { describe, expect, it } from 'vitest';
import type { FormControlObject } from '../model';
import { controlPreviewSvg } from './control-preview';

const control = (name: unknown) => ({ name }) as unknown as FormControlObject;

describe('controlPreviewSvg', () => {
	it('escapes the name and the picture link into attributes', () => {
		const svg = controlPreviewSvg(control('A "B" <C>'), 'data:image/png;base64,AA==&x="', 40, 20);
		expect(svg).toContain('aria-label="A &quot;B&quot; &lt;C&gt;"');
		expect(svg).toContain('href="data:image/png;base64,AA==&amp;x=&quot;"');
		expect(svg).toContain('width="40" height="20" viewBox="0 0 40 20"');
	});

	it('never prints a value that is not what its type says', () => {
		const shifting = { toString: () => '"/><script>x</script><image href="' };
		const svg = Reflect.apply(controlPreviewSvg, undefined, [
			control(shifting),
			shifting,
			'1" onload="x',
			Number.NaN,
		]) as string;
		expect(svg).not.toContain('script');
		expect(svg).not.toContain('onload');
		expect(svg).toContain('aria-label="ActiveX control"');
		expect(svg).toContain('href=""');
		expect(svg).toContain('viewBox="0 0 1 1"');
	});
});
