import * as XLSX from 'xlsx';
import fs from 'fs';
import { ExcelConverterService } from '../src/app/core/excel-converter.service.ts';

async function main() {
  const path =
    '/Users/juanpivl/Library/Application Support/Cursor/AgentStores/cursor_agent_stores/bc-eb618c52-16e7-4fd6-b8a2-dce41ef07b93/files/uploads/Primero en entrar, último en salir (2).xlsx';
  const buf = fs.readFileSync(path);
  const file = new File([buf], 'checador.xlsx', {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  // Also print detected headers via matrix for the report
  const wb = XLSX.read(buf, { type: 'buffer', cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const matrix = XLSX.utils.sheet_to_json<(string | number | Date | boolean | null)[]>(sheet, {
    header: 1,
    defval: '',
    raw: true,
  });

  const svc = new ExcelConverterService();
  const table = svc.extractTable(matrix);
  console.log('headerRowIndex', table.headerRowIndex);
  console.log('headers', table.headers);
  console.log('dataRows', table.dataRows.length);

  const result = await svc.parseFile(file);
  console.log('sourceRowCount', result.sourceRowCount);
  console.log('erpRows', result.rows.length);
  console.log('issues', result.issues.length);
  console.log('--- all ERP ---');
  for (const r of result.rows) {
    console.log(JSON.stringify(r));
  }
  console.log('--- ENTRADA sample ---');
  console.log(result.rows.find((r) => r.TIPO === 'ENTRADA'));
  console.log('--- SALIDA sample ---');
  console.log(result.rows.find((r) => r.TIPO === 'SALIDA'));
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
