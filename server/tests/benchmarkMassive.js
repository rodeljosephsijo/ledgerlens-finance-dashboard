import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { connectDB, disconnectDB } from '../src/db.js';
import { User } from '../src/models/User.js';
import { Workbook } from '../src/models/Workbook.js';
import { FormulaIssue } from '../src/models/FormulaIssue.js';
import { commitImportBatch, previewImportBatch } from '../src/services/import/pipeline.js';
import { buildDashboardData } from '../src/services/dashboard/aggregator.js';
import { hashPassword } from '../src/utils/security.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const massivePath = path.resolve(__dirname, '../../Massive_Finance_Workbook.xlsx');

const conn = await connectDB();
await conn.db.dropDatabase();
const t0 = Date.now();
const file = { originalname: 'Massive_Finance_Workbook.xlsx', buffer: fs.readFileSync(massivePath) };
const u = await User.create({ email: 'massive@test.local', name: 'Massive', passwordHash: await hashPassword('Pass1234!') });
const wb = await Workbook.create({ userId: u._id, name: 'Massive Test' });

const tPrev = Date.now();
const prev = await previewImportBatch(wb._id, [file]);
console.log(`Preview (${Date.now() - tPrev}ms): ${prev.sheets.length} sheets`);
for (const s of prev.sheets) {
  console.log(`  - ${s.name}: mode=${s.mode}, hdr=${s.headerRowIndex}, rows=${s.dataRowCount}, totals=${JSON.stringify(s.totalsRowIndices)}, role=${s.mapping.role}/${s.mapping.subRole}, fx=${s.formulaCount}`);
}

const tCom = Date.now();
const com = await commitImportBatch(wb._id, [file], {});
console.log(`Commit (${Date.now() - tCom}ms):`, JSON.stringify(com.calcSummary));
console.log(`Totals checks (${com.totalsChecks.length}): passed=${com.totalsChecks.filter((c) => c.status === 'match').length}, failed=${com.totalsChecks.filter((c) => c.status === 'mismatch').length}`);
for (const tc of com.totalsChecks.filter((c) => c.status === 'mismatch').slice(0, 10)) {
  console.log('  MISMATCH:', tc.sheetName, tc.cellRef, 'imp=', tc.importedSum, 'hf=', tc.calculatedTotal, 'orig=', tc.originalExcelTotal, 'diff=', tc.diff);
}
const issues = await FormulaIssue.find({ workbookId: wb._id }).lean();
const byType = {};
for (const i of issues) byType[i.issueType] = (byType[i.issueType] || 0) + 1;
console.log('Issues by type:', byType);
for (const i of issues.slice(0, 12)) {
  console.log(`  [${i.issueType}] ${i.sheetName}!${i.cellRef}: ${i.message} | f=${i.formula}`);
}
const dash = await buildDashboardData(u._id, wb._id);
console.log('Dashboard KPIs:', JSON.stringify(dash.kpis));
console.log(`Total elapsed: ${Date.now() - t0}ms`);
await disconnectDB();
