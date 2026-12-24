/** What each mount on the page in `source` mounts. */
export function findPageOverlays(source: string): string[];
/** Every mount on the page under `dir`, as `path: name`, sorted. */
export function pageOverlaysIn(dir: string): string[];
