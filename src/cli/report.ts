/** uta report -- results/<runId>   (or --run <runId>; default: latest run) → results/<runId>/report.xlsx */
import path from 'node:path';
import { buildExcelReport } from '../reporting/excel.js';
import { latestRunId, relToProject } from '../run/run-files.js';

const args = process.argv.slice(2);
const flag = args.indexOf('--run');
const given = flag >= 0 ? args[flag + 1] : args.find((a) => !a.startsWith('--'));
const runId = given ? path.basename(given.replace(/[\\/]+$/, '')) : latestRunId();
if (!runId) {
  console.error('No runs found in results/.');
  process.exit(2);
}
buildExcelReport(runId).then((f) => console.log(`Excel report: ${relToProject(f)}`)).catch((e) => {
  console.error((e as Error).message);
  process.exit(1);
});
