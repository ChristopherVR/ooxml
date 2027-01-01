// Date filters use xlrd2 even in workbooks with no pictures. Keep the namespace
// lookup independent of the rich-value reader and its image decoders.
export const RICH_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
export const RICH_REL_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel';
export const RICH_TYPES_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
