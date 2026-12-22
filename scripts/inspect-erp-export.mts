import * as XLSX from 'xlsx';
import fs from 'fs';
import path from 'path';
import { execSync } from 'child_process';
import { ExcelConverterService } from '../src/app/core/excel-converter.service.ts';

const SAMPLE =
  '/Users/juanpivl/Library/Application Support/Cursor/AgentStores/cursor_agent_stores/bc-eb618c52-16e7-4fd6-b8a2-dce41ef07b93/files/uploads/Primero en entrar, último en salir (2).xlsx';

function inspectWorkbook(label: string, filePath: string) {
  const buf = fs.readFileSync(filePath);
  const wb = XLSX.read(buf, { type: 'buffer', cellDates: true, raw: true });
  console.log(`\n=== ${label} ===`);
  console.log('path:', filePath);
  console.log('sheets:', wb.SheetNames);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  console.log('ref:', sheet['!ref']);

  const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
  for (let R = range.s.r; R <= Math.min(range.e.r, 2); R++) {
    for (let C = range.s.c; C <= range.e.c; C++) {
      const addr = XLSX.utils.encode_cell({ r: R, c: C });
      const cell = sheet[addr];
      if (!cell) {
        console.log(addr, '(empty)');
        continue;
      }
      console.log(
        addr,
        JSON.stringify({ t: cell.t, v: cell.v, w: cell.w, z: cell.z, typeof_v: typeof cell.v }),
      );
    }
  }

  const rows = XLSX.utils.sheet_to_json(sheet, { defval: null, raw: true });
  console.log('rowCount:', rows.length);
  console.log('headers:', rows[0] ? Object.keys(rows[0] as object) : []);
  console.log('sample FECHA:', (rows[0] as { FECHA?: string })?.FECHA);
  console.log('sample CVE_EMPL:', (rows[0] as { CVE_EMPL?: string })?.CVE_EMPL);
}

function peekZip(label: string, filePath: string) {
  if (!filePath.toLowerCase().endsWith('.xlsx')) {
    console.log(`\n--- ${label} zip peek: (not xlsx) ---`);
    return;
  }
  const dir = `/tmp/erp-peek-${label.replace(/\W+/g, '_')}`;
  fs.rmSync(dir, { recursive: true, force: true });
  fs.mkdirSync(dir);
  execSync(`unzip -q ${JSON.stringify(filePath)} -d ${JSON.stringify(dir)}`);
  const hasSST = fs.existsSync(path.join(dir, 'xl/sharedStrings.xml'));
  console.log(`\n--- ${label} OOXML ---`);
  console.log('has sharedStrings.xml:', hasSST);
  const sheetXml = fs.readFileSync(path.join(dir, 'xl/worksheets/sheet1.xml'), 'utf8');
  const cellTypeMatch = sheetXml.match(/t="[^"]+"/g)?.slice(0, 8);
  console.log('cell t= samples:', cellTypeMatch);
  const wbXml = fs.readFileSync(path.join(dir, 'xl/workbook.xml'), 'utf8');
  console.log('workbook sheets snippet:', wbXml.match(/<sheet [^>]+>/)?.[0]);
}

async function main() {
  const svc = new ExcelConverterService();
  const buf = fs.readFileSync(SAMPLE);
  const file = new File([buf], 'sample.xlsx');
  const result = await svc.parseFile(file);
  console.log('erp rows from sample:', result.rows.length);

  const desktop = path.join(process.env.HOME || '', 'Desktop');
  const outXlsx = path.join(desktop, 'erp-asistencia-prueba.xlsx');
  const outXls = path.join(desktop, 'erp-asistencia-prueba.xls');
  const outProject = path.join(
    process.env.HOME || '',
    'Desktop/checador-guaymasprotein/erp-asistencia-prueba.xlsx',
  );

  const workbook = svc.buildErpWorkbook(result.rows);

  XLSX.writeFile(workbook, outXlsx, {
    bookType: 'xlsx',
    bookSST: true,
    compression: true,
  });
  XLSX.writeFile(workbook, outXls, { bookType: 'biff5' });
  XLSX.writeFile(workbook, outProject, {
    bookType: 'xlsx',
    bookSST: true,
    compression: true,
  });

  inspectWorkbook('NEW xlsx', outXlsx);
  peekZip('NEW', outXlsx);
  console.log('Generated BIFF5 xls at:', outXls);

  // Compare with previously generated OLD if present
  const oldPath = path.join(desktop, 'erp-asistencia-OLD-inspect.xlsx');
  if (fs.existsSync(oldPath)) {
    peekZip('OLD', oldPath);
  }

  console.log('\nWritten:');
  console.log('-', outXlsx);
  console.log('-', outXls);
  console.log('-', outProject);
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
