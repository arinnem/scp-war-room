#!/usr/bin/env node
/**
 * Kiểm tra và đối chiếu một file Excel Gantt 5 sheet (.xlsx) với bộ dữ liệu chuẩn trong gantt/gantt-core.js.
 * Dùng khi cập nhật file mẫu SCP_Gantt_MVPs_Resilient_Database-v4.xlsx:
 *   node tools/sync-gantt-seed.js <duong-dan-toi-file.xlsx> [--json]
 */
const fs = require('fs');
const path = require('path');
const Core = require('../gantt/gantt-core.js');
const Xlsx = require('../gantt/gantt-xlsx.js');

async function main() {
  const args = process.argv.slice(2);
  const filePath = args.find((a) => !a.startsWith('--'));
  const emitJson = args.includes('--json');
  if (!filePath) {
    console.error('Cách dùng: node tools/sync-gantt-seed.js <file.xlsx> [--json]');
    process.exit(1);
  }
  const abs = path.resolve(filePath);
  const raw = fs.readFileSync(abs);
  const ab = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength);
  const imp = await Xlsx.importWorkbookBuffer(ab, Core);
  const check = Core.recomputeScheduleAndValidate(imp);

  if (emitJson) {
    process.stdout.write(JSON.stringify({
      config: imp.config,
      holidays: imp.holidays,
      blocksRef: imp.blocksRef,
      meetings: imp.meetings,
      items: imp.items,
      warnings: check.warnings,
    }, null, 2) + '\n');
    return;
  }

  const base = Core.createDefaultData();
  const baseByWbs = Object.fromEntries(base.items.map((x) => [x.wbs, x]));
  const diffs = [];
  for (const it of imp.items) {
    const prev = baseByWbs[it.wbs];
    if (!prev) {
      diffs.push(`+ WBS ${it.wbs}: ${it.name}`);
      continue;
    }
    for (const field of ['name', 'pic', 'support', 'deliverable', 'start', 'end', 'priority']) {
      if (String(prev[field]) !== String(it[field])) {
        diffs.push(`~ WBS ${it.wbs}.${field}: "${prev[field]}" -> "${it[field]}"`);
      }
    }
  }
  console.log(`Sheets (${imp.sheetNames.length}): ${imp.sheetNames.join(', ')}`);
  console.log(`Items: ${imp.items.length} | Meetings: ${imp.meetings.length} | Blocks: ${imp.blocksRef.length} | Holidays: ${imp.holidays.length} | Warnings: ${check.warnings.length}`);
  if (diffs.length) {
    console.log('Differences vs canonical gantt-core.js seed:');
    diffs.forEach((d) => console.log('  ' + d));
  } else {
    console.log('100% aligned with canonical gantt-core.js seed.');
  }
}

main().catch((err) => {
  console.error(err && err.message ? err.message : String(err));
  process.exit(1);
});
