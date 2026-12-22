export function importedNames(code: string, specifier: string): Set<string>;
export function exportedNames(code: string): Set<string>;
export function missingImports(entry: string, specifier: string, provider: string): string[];
export function entryFiles(dist: string, entry: string): string[];
export function checkEntryImports(dist: string): void;
