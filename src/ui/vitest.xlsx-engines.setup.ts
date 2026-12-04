// The published `ooxml-core` bundles import Excel's engines (charts, SmartArt, shape geometry)
// statically, so a workbook's synchronous APIs work at once there; the tests resolve the core to
// its sources, where each engine is a dynamic import. Registering them here gives the tests the
// published behaviour. On-demand loading is tested in the core (`xlsx/chart-engine.test.ts`,
// `xlsx/drawing-engines.test.ts`), in `xlsx/grid/drawings.test.ts` and in the browser suites.
import '../core/xlsx/chart-kit';
import '../core/xlsx/smart-art-kit';
