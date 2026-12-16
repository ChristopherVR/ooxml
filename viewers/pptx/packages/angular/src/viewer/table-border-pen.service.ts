/**
 * table-border-pen.service.ts: the viewer's Table Design > Draw Borders pen (Pen Style, Pen
 * Weight, Pen Color), which Borders draws with. Shared owns the pen and its galleries
 * (`createTableBorderPen`); this service only gives every ribbon gallery of one viewer the same
 * pen. Provided at the component level (`POWER_POINT_VIEWER_PROVIDERS`) so it lives as long as
 * the viewer.
 *
 * @module viewer/table-border-pen
 */
import { Injectable } from '@angular/core';
import { createTableBorderPen } from 'ooxml-ui/pptx';
import type { TableBorderPenStore } from 'ooxml-ui/pptx';

@Injectable()
export class TableBorderPenService {
	readonly pen: TableBorderPenStore = createTableBorderPen();
}
