/**
 * table-view-options.service.ts: the viewer's table view preferences (Table Layout > View
 * Gridlines). Shared owns the store and its gallery (`createTableViewOptions`); this service only
 * gives every ribbon gallery of one viewer the same store. Provided at the component level
 * (`POWER_POINT_VIEWER_PROVIDERS`) so it lives as long as the viewer. Nothing is written to the deck.
 *
 * @module viewer/table-view-options
 */
import { Injectable } from '@angular/core';
import { createTableViewOptions } from 'ooxml-ui/pptx';
import type { TableViewOptionsStore } from 'ooxml-ui/pptx';

@Injectable()
export class TableViewOptionsService {
	readonly options: TableViewOptionsStore = createTableViewOptions();
}
