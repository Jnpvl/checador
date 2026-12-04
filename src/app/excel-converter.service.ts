import { Injectable } from '@angular/core';
import * as XLSX from 'xlsx';

export interface ErpRow {
  CVE_EMPL: string;
  FECHA: string;
  'LUGAR.': string;
  CVE_SUC: string;
  TIPO: 'ENTRADA' | 'SALIDA';
}

export interface ConversionIssue {
  rowNumber: number;
  employeeId: string;
  employeeName: string;
  message: string;
}

export interface ConversionResult {
  rows: ErpRow[];
  issues: ConversionIssue[];
  sourceRowCount: number;
}

const FIXED_LUGAR = 'GENERAL';
const FIXED_SUC = 'MAT';

/** Canonical header keys after normalization */
const HEADER_ALIASES: Record<string, string[]> = {
  nombre: ['nombre', 'name', 'nombres'],
  apellido: ['apellido', 'apellidos', 'lastname', 'apellido paterno'],
  id: ['id', 'cve empl', 'cve_empl', 'empleado', 'num empleado', 'numero empleado', 'no empleado'],
  departamento: ['departamento', 'depto', 'area'],
  fecha: ['fecha'],
  horario: ['horario'],
  horaInicio: ['hora de inicio del trabajo', 'hora inicio', 'inicio trabajo'],
  horaFinal: ['hora final del trabajo', 'hora final', 'fin trabajo'],
  entrada: [
    'primer registro de entrada',
    'primer registro entrada',
    'registro de entrada',
    'entrada',
    'hora entrada',
  ],
  salida: [
    'ultimo registro de salida',
    'último registro de salida',
    'ultimo registro salida',
    'registro de salida',
    'salida',
    'hora salida',
  ],
  horasTrabajadas: ['horas trabajadas', 'horas'],
};

@Injectable({ providedIn: 'root' })
export class ExcelConverterService {
  async parseFile(file: File): Promise<ConversionResult> {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) {
      throw new Error('El archivo no contiene hojas.');
    }

    const sheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json<(string | number | Date | boolean | null)[]>(sheet, {
      header: 1,
      defval: '',
      raw: true,
    });

    const { headers, dataRows, headerRowIndex } = this.extractTable(matrix);
    if (!headers.length || !dataRows.length) {
      throw new Error(
        'No se encontró la tabla del checador. Se esperan columnas como Nombre, ID, Primer registro de entrada.',
      );
    }

    const rawRows = dataRows.map((cells) => {
      const obj: Record<string, unknown> = {};
      headers.forEach((header, col) => {
        if (header) {
          obj[header] = cells[col] ?? '';
        }
      });
      return obj;
    });

    return this.convertRows(rawRows, headerRowIndex + 2);
  }

  /**
   * Locates the real header row (checador exports often have title rows above).
   */
  extractTable(
    matrix: (string | number | Date | boolean | null)[][],
  ): {
    headers: string[];
    dataRows: (string | number | Date | boolean | null)[][];
    headerRowIndex: number;
  } {
    let headerRowIndex = -1;
    let headers: string[] = [];

    for (let i = 0; i < matrix.length; i++) {
      const cells = (matrix[i] ?? []).map((c) => this.asText(c));
      const normalized = cells.map((c) => this.normalizeHeader(c));
      const hasNombre = normalized.includes('nombre');
      const hasId = normalized.includes('id');
      const hasEntrada = normalized.some(
        (c) => c.includes('primer registro') || c === 'entrada' || c.includes('registro de entrada'),
      );

      if (hasNombre && hasId && (hasEntrada || normalized.includes('fecha'))) {
        headerRowIndex = i;
        headers = cells;
        break;
      }
    }

    if (headerRowIndex < 0) {
      return { headers: [], dataRows: [], headerRowIndex: -1 };
    }

    const dataRows = matrix
      .slice(headerRowIndex + 1)
      .filter((row) => {
        const cells = row ?? [];
        return cells.some((cell) => {
          const text = this.asText(cell);
          return text !== '' && !this.isMissingToken(text);
        });
      });

    return { headers, dataRows, headerRowIndex };
  }

  convertRows(rawRows: Record<string, unknown>[], firstDataExcelRow = 2): ConversionResult {
    const rows: ErpRow[] = [];
    const issues: ConversionIssue[] = [];

    rawRows.forEach((raw, index) => {
      const mapped = this.mapRowHeaders(raw);
      const rowNumber = firstDataExcelRow + index;
      const employeeId = this.asText(mapped['id']);
      const nombre = this.asText(mapped['nombre']);
      const apellido = this.asText(mapped['apellido']);
      const employeeName = [nombre, apellido].filter(Boolean).join(' ').trim() || '(sin nombre)';

      if (!employeeId) {
        issues.push({
          rowNumber,
          employeeId: '',
          employeeName,
          message: 'Falta ID del empleado; se omitió la fila completa.',
        });
        return;
      }

      const entradaRaw = mapped['entrada'];
      const salidaRaw = mapped['salida'];
      const fechaFallback = mapped['fecha'];
      const horaInicio = mapped['horaInicio'];
      const horaFinal = mapped['horaFinal'];

      // Prefer checador punch; if missing (--/vacío), fall back to scheduled start/end + Fecha.
      const entradaFecha =
        this.normalizeToErpFecha(entradaRaw, fechaFallback) ??
        this.normalizeToErpFecha(horaInicio, fechaFallback);
      const salidaFecha =
        this.normalizeToErpFecha(salidaRaw, fechaFallback) ??
        this.normalizeToErpFecha(horaFinal, fechaFallback);

      if (entradaFecha) {
        rows.push({
          CVE_EMPL: employeeId,
          FECHA: entradaFecha,
          'LUGAR.': FIXED_LUGAR,
          CVE_SUC: FIXED_SUC,
          TIPO: 'ENTRADA',
        });
      } else {
        issues.push({
          rowNumber,
          employeeId,
          employeeName,
          message:
            'No se pudo generar ENTRADA: sin registro de entrada ni Hora de inicio del trabajo + Fecha.',
        });
      }

      if (salidaFecha) {
        rows.push({
          CVE_EMPL: employeeId,
          FECHA: salidaFecha,
          'LUGAR.': FIXED_LUGAR,
          CVE_SUC: FIXED_SUC,
          TIPO: 'SALIDA',
        });
      } else {
        issues.push({
          rowNumber,
          employeeId,
          employeeName,
          message:
            'No se pudo generar SALIDA: sin registro de salida ni Hora final del trabajo + Fecha.',
        });
      }
    });

    return {
      rows,
      issues,
      sourceRowCount: rawRows.length,
    };
  }

  downloadErpExcel(rows: ErpRow[], filename = 'erp-asistencia.xlsx'): void {
    const worksheet = XLSX.utils.json_to_sheet(rows, {
      header: ['CVE_EMPL', 'FECHA', 'LUGAR.', 'CVE_SUC', 'TIPO'],
    });

    worksheet['!cols'] = [
      { wch: 12 },
      { wch: 26 },
      { wch: 12 },
      { wch: 10 },
      { wch: 10 },
    ];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'ERP');
    XLSX.writeFile(workbook, filename);
  }

  private mapRowHeaders(raw: Record<string, unknown>): Record<string, unknown> {
    const byNormalized = new Map<string, unknown>();
    for (const [key, value] of Object.entries(raw)) {
      byNormalized.set(this.normalizeHeader(key), value);
    }

    const result: Record<string, unknown> = {};
    for (const [canonical, aliases] of Object.entries(HEADER_ALIASES)) {
      for (const alias of aliases) {
        const norm = this.normalizeHeader(alias);
        if (byNormalized.has(norm)) {
          result[canonical] = byNormalized.get(norm);
          break;
        }
      }
    }
    return result;
  }

  private normalizeHeader(value: string): string {
    return value
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[._]/g, ' ')
      .replace(/[^a-z0-9\s]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  private isMissingToken(text: string): boolean {
    const t = text.trim().toLowerCase();
    return (
      t === '' ||
      t === '--' ||
      t === '-' ||
      t === '—' ||
      t === 'n/a' ||
      t === 'na' ||
      t === 'null' ||
      t === 'sin registro'
    );
  }

  private asText(value: unknown): string {
    if (value == null) return '';
    if (value instanceof Date) {
      // Keep ISO-ish for rare Date headers; data dates go through parseFlexibleDate.
      return value.toISOString();
    }
    return String(value).trim();
  }

  /**
   * Normalizes checador datetime values into ERP format:
   * dd/mm/yyyy hh:mm:ss AM/PM
   */
  normalizeToErpFecha(primary: unknown, fechaFallback?: unknown): string | null {
    if (typeof primary === 'string' && this.isMissingToken(primary)) {
      return null;
    }
    if (primary instanceof Date && !Number.isNaN(primary.getTime())) {
      return this.formatErpFecha(primary);
    }

    const date =
      this.parseFlexibleDate(primary) ?? this.combineFechaWithTime(fechaFallback, primary);
    if (!date || Number.isNaN(date.getTime())) {
      return null;
    }
    return this.formatErpFecha(date);
  }

  private parseFlexibleDate(value: unknown): Date | null {
    if (value == null || value === '') return null;
    if (typeof value === 'string' && this.isMissingToken(value)) return null;

    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return value;
    }

    if (typeof value === 'number' && Number.isFinite(value)) {
      // Excel serial date
      const parsed = XLSX.SSF.parse_date_code(value);
      if (!parsed) return null;
      return new Date(
        parsed.y,
        parsed.m - 1,
        parsed.d,
        parsed.H || 0,
        parsed.M || 0,
        Math.floor(parsed.S || 0),
      );
    }

    const text = String(value).trim();
    if (!text || this.isMissingToken(text)) return null;

    // dd/mm/yyyy[ hh:mm[:ss][ AM/PM]]
    const match = text.match(
      /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?)?$/,
    );
    if (match) {
      let day = Number(match[1]);
      let month = Number(match[2]);
      let year = Number(match[3]);
      let hour = match[4] != null ? Number(match[4]) : 0;
      const minute = match[5] != null ? Number(match[5]) : 0;
      const second = match[6] != null ? Number(match[6]) : 0;
      const ampm = match[7]?.toUpperCase();

      if (year < 100) year += 2000;

      // Prefer dd/mm/yyyy (Mexico). If month > 12 and day <= 12, swap (incoming was mm/dd).
      if (month > 12 && day <= 12) {
        const tmp = day;
        day = month;
        month = tmp;
      }

      if (ampm === 'PM' && hour < 12) hour += 12;
      if (ampm === 'AM' && hour === 12) hour = 0;

      return new Date(year, month - 1, day, hour, minute, second);
    }

    // ISO-ish fallback
    const iso = new Date(text);
    return Number.isNaN(iso.getTime()) ? null : iso;
  }

  private combineFechaWithTime(fecha: unknown, timeLike: unknown): Date | null {
    const base = this.parseFlexibleDate(fecha);
    if (!base) return null;

    const timeText = this.asText(timeLike);
    if (this.isMissingToken(timeText)) return null;

    const timeMatch = timeText.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM|am|pm)?$/);
    if (!timeMatch) return null;

    let hour = Number(timeMatch[1]);
    const minute = Number(timeMatch[2]);
    const second = timeMatch[3] != null ? Number(timeMatch[3]) : 0;
    const ampm = timeMatch[4]?.toUpperCase();
    if (ampm === 'PM' && hour < 12) hour += 12;
    if (ampm === 'AM' && hour === 12) hour = 0;

    return new Date(base.getFullYear(), base.getMonth(), base.getDate(), hour, minute, second);
  }

  private formatErpFecha(date: Date): string {
    const day = String(date.getDate()).padStart(2, '0');
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const year = date.getFullYear();

    let hours = date.getHours();
    const minutes = String(date.getMinutes()).padStart(2, '0');
    const seconds = String(date.getSeconds()).padStart(2, '0');
    const ampm = hours >= 12 ? 'PM' : 'AM';
    hours = hours % 12;
    if (hours === 0) hours = 12;
    const hourText = String(hours).padStart(2, '0');

    return `${day}/${month}/${year} ${hourText}:${minutes}:${seconds} ${ampm}`;
  }
}
