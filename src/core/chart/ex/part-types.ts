// The content type and relationship type of an extended chart part, apart from the code that
// writes a new one (`new-part.ts`): what copies or saves an existing part needs only these.
export const CHART_EX_PART_CONTENT_TYPE = 'application/vnd.ms-office.chartex+xml';
/** The relationship type from a document part to an extended chart part. */
export const CHART_EX_RELATIONSHIP_TYPE =
	'http://schemas.microsoft.com/office/2014/relationships/chartEx';
