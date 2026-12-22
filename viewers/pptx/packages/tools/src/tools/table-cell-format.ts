// Compatibility exports: all document operations are owned by OOXML core.
import { apiToolsTableCellFormat as operations } from 'ooxml-core/pptx/automation';

export type FormatTableCellsParams = operations.FormatTableCellsParams;
export const formatTableCells = operations.formatTableCells;
