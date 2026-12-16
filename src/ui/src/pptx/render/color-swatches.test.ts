import { describe, expect, it } from 'vitest';

import * as form from '../../form/color-swatches';
import { OFFICE_COLOR_SWATCH_HEXES, OFFICE_COLOR_SWATCHES } from './color-swatches';

describe('render/color-swatches', () => {
	it('re-exports the one shared catalogue', () => {
		expect(OFFICE_COLOR_SWATCHES).toBe(form.OFFICE_COLOR_SWATCHES);
		expect(OFFICE_COLOR_SWATCH_HEXES).toBe(form.OFFICE_COLOR_SWATCH_HEXES);
	});
});
