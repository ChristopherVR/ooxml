/**
 * Host-supplied data for Data > Edit Links, Refresh and Get Data. Core and the editors make no
 * network request and read no file of their own: a host that wants links updated or connections
 * refreshed supplies these providers (its own backend, a file picker, a service), and a missing
 * provider turns the command off with a reason. See `PRIVACY.md`.
 */
import type { FileOrigin } from './active-content';

/** The workbook a link points at, as the host resolved it. */
export interface LinkedWorkbookFile {
	/** The workbook bytes (`.xlsx`, `.xlsm`, `.xls` or CSV). */
	bytes: Uint8Array;
	/** A file name, so the reader can tell the format. */
	name?: string;
	/**
	 * Where a file for `macro` came from. `internet` blocks its macros: its message bar is red and has
	 * no Enable Content.
	 */
	origin?: FileOrigin;
}

/** What the editor knows about the link whose values it wants. */
export interface LinkedWorkbookRequest {
	/** The link target as the workbook stores it (a path, `file:///` address or URL). */
	target: string;
	/** Zero-based link index. */
	index: number;
	/**
	 * What the file is for: `values` (Edit Links reads its cells) or `macro` (a button names a macro
	 * in it, and the user chose to open it), so a host can answer one and refuse the other. Only the
	 * spreadsheet editor asks for `macro`.
	 */
	purpose: 'values' | 'macro';
	signal?: AbortSignal;
}

/** Resolves a linked workbook's bytes; return `undefined` when the host cannot reach it. */
export interface LinkedWorkbookProvider {
	resolve(request: LinkedWorkbookRequest): Promise<LinkedWorkbookFile | undefined>;
}

/** A connection as handed to the host. Nothing sensitive beyond what the workbook itself stores. */
export interface ConnectionDescriptor {
	id: number;
	name: string;
	description?: string;
	/** `text`, `oledb`, `odbc`, `web`, ... */
	kind: string;
	/** Source file, URL or data source named by the connection, when it has one. */
	source?: string;
	/** Power Query connection: the host runs the query by name (the M script stays in the file). */
	queryName?: string;
}

export interface ConnectionRefreshRequest {
	connection: ConnectionDescriptor;
	/** The most rows and columns the editor will take; more are cut and reported. */
	maxRows: number;
	maxColumns: number;
	signal?: AbortSignal;
}

/** The scalar a refreshed cell can hold. */
export type RefreshedValue = string | number | boolean | null;

/** The table a refresh returns: the editor writes it into the query table's range. */
export interface ConnectionRefreshResult {
	/** Column headers; written as the first row when the query table has headers. */
	columns?: readonly string[];
	rows: readonly (readonly RefreshedValue[])[];
}

/** Refreshes connections: return the table the connection now produces, or throw to report. */
export interface ConnectionRefreshProvider {
	/** Whether the host can refresh this connection (default: every one). */
	canRefresh?(connection: ConnectionDescriptor): boolean;
	refresh(request: ConnectionRefreshRequest): Promise<ConnectionRefreshResult>;
}

/** The Get Data entries a host can take over: From Web, From Database and From Other Sources. */
export type GetDataSourceKind = 'web' | 'database' | 'other';

export interface GetDataRequest {
	kind: GetDataSourceKind;
	/** The most rows and columns the editor will take; more are cut and reported. */
	maxRows: number;
	maxColumns: number;
	signal?: AbortSignal;
}

/** The table a source produced; it becomes a table on a new sheet. */
export interface GetDataTable extends ConnectionRefreshResult {
	/** Name for the new sheet. */
	name?: string;
	/**
	 * Saves a connection with the table, so Refresh can ask `connections.refresh` for it again, also
	 * after the workbook is saved and reopened. The file holds the name, description and source as
	 * given here: leave out passwords and tokens. Absent: the table is plain data.
	 */
	connection?: {
		name: string;
		description?: string;
		/** What the host needs to find the data again; `ConnectionDescriptor.source` on refresh. */
		source?: string;
	};
}

/**
 * Get Data from sources the editor cannot read itself. The host shows its own picker or sign-in,
 * reads the source and returns the rows; `undefined` means the user cancelled.
 */
export interface GetDataProvider {
	/** The entries this host serves; the others stay off with the reason. */
	kinds: readonly GetDataSourceKind[];
	load(request: GetDataRequest): Promise<GetDataTable | undefined>;
}

/** The `dataSources` section of a customization. */
export interface DataSourceCustomization {
	/** Update Values and Change Source read linked workbooks through this. */
	linkedWorkbooks?: LinkedWorkbookProvider;
	/** Refresh and Refresh All run connections through this. */
	connections?: ConnectionRefreshProvider;
	/** Get Data > From Web, From Database and From Other Sources read through this. */
	getData?: GetDataProvider;
}
