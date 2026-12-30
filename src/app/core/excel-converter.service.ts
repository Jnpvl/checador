import { Injectable } from '@angular/core';
import * as XLSX from 'xlsx';

export interface ErpRow {
  CVE_EMPL: string;
  /** Display/export pattern: dd/mm/yyyy hh:mm:ss AM/PM */
  FECHA: string;
  LUGAR: string;
  CVE_SUC: string;
  TIPO: 'ENTRADA' | 'SALIDA';
  /** SALIDA pasó medianoche → movida a 11:59 PM del día de entrada (negrita) */
  midnightAdjusted?: boolean;
  /**
   * Solo UI: punch inferido por relleno (Checador viejo).
   * No se escribe en el .xls BIFF5 del ERP.
   */
  rellenado?: boolean;
}

const ERP_HEADERS = ['CVE_EMPL', 'FECHA', 'LUGAR', 'CVE_SUC', 'TIPO'] as const;
const LEN = { CVE_EMPL: 10, LUGAR: 10, CVE_SUC: 3, TIPO: 10 } as const;

export interface ConversionIssue {
  rowNumber: number;
  employeeId: string;
  employeeName: string;
  message: string;
}

/** Semáforo del preview checador → ERP */
export type ChecadorRowStatus =
  | 'complete'
  | 'filled_salida'
  | 'filled_entrada'
  | 'incomplete'
  | 'omitted';

export interface ChecadorPreviewRow {
  rowNumber: number;
  status: ChecadorRowStatus;
  /** Tooltip explicando el relleno o la falta */
  tooltip: string | null;
  nombre: string;
  apellido: string;
  id: string;
  departamento: string;
  fecha: string;
  horario: string;
  horaInicio: string;
  horaFinal: string;
  /** Primer registro de entrada (display; puede venir rellenado) */
  entrada: string;
  /** Último registro de salida real del checador (display) */
  salida: string;
  /** true si entrada se tomó de Hora de inicio del trabajo */
  entradaFilled: boolean;
  /** true si salida se tomó de Hora final del trabajo */
  salidaFilled: boolean;
  /** SALIDA pasó medianoche → en ERP va 11:59 PM */
  midnightAdjusted?: boolean;
  /** FECHA SALIDA que sí se exporta al ERP (11:59 PM) */
  salidaErp?: string;
  /** Tiempo después de las 3:00 AM hasta la salida real (día mayor) */
  tiempoExtra?: string;
  horasTrabajadas: string;
}

/** Preview del Checador viejo (nómina) */
export type NominaRowStatus =
  | 'complete'
  | 'filled_salida'
  | 'filled_entrada'
  | 'incomplete'
  | 'omitted';

/** Motivo en col. A cuando no hay Ent./Sal. */
export type NominaIncidencia =
  | 'descanso'
  | 'permiso'
  | 'vacaciones'
  | 'incapacidad'
  | 'falta';

/** Turno inferido por proximidad de Ent./Sal. (Checador viejo) */
export type NominaShiftPattern = 'cerca_9' | 'cerca_16' | 'cerca_20';

export interface NominaPreviewRow {
  rowNumber: number;
  status: NominaRowStatus;
  tooltip: string | null;
  id: string;
  nombre: string;
  dia: string;
  entrada: string;
  salida: string;
  /** Falta Ent. en el origen (aunque luego se rellene) */
  entradaMissing: boolean;
  /** Falta Sal. en el origen (aunque luego se rellene) */
  salidaMissing: boolean;
  /** Ent. inferida por regla de proximidad */
  entradaFilled: boolean;
  /** Sal. inferida por regla de proximidad */
  salidaFilled: boolean;
  /** Salida cruzó medianoche (ej. Ent. 7PM → Sal. 2AM) */
  nightShiftRolled: boolean;
  /** Col. A: Descanso, Permiso, Vacaciones, Incapacidad, Falta */
  incidencia?: NominaIncidencia | null;
  /** Etiqueta legible de la incidencia */
  incidenciaLabel?: string | null;
  /** Patrón de turno usado al rellenar */
  shiftPattern?: NominaShiftPattern | null;
  /** SALIDA pasada de medianoche → en ERP va 11:59 PM */
  midnightAdjusted?: boolean;
  /** FECHA SALIDA que sí se exporta al ERP (11:59 PM) */
  salidaErp?: string;
  /** Tiempo después de las 3:00 AM hasta la salida real (día mayor) */
  tiempoExtra?: string;
}

export interface ConversionResult {
  rows: ErpRow[];
  issues: ConversionIssue[];
  sourceRowCount: number;
  /** Preview del Excel checador High Link */
  checadorPreview?: ChecadorPreviewRow[];
  /** Preview del Checador viejo / nómina */
  nominaPreview?: NominaPreviewRow[];
}

/** Vista de solo lectura: Tarjeta de registro de tiempo total. */
export interface TarjetaSheetView {
  sheetName: string;
  /** Filas de título / metadatos encima de la tabla. */
  preamble: string[];
  headers: string[];
  rows: string[][];
}

/** Tabla de origen con valores rellenados visibles (solo UI). */
export interface TarjetaOrigenDisplayRow {
  cells: string[];
  /** true = celda mostrada por relleno de horario (amarillo). */
  filled: boolean[];
}

/** Archivo que no corresponde al formato de Tarjeta de registro de tiempo total. */
export class TarjetaFormatError extends Error {
  constructor(message = 'archivo incorrecto') {
    super(message);
    this.name = 'TarjetaFormatError';
  }
}

/** Encabezados de la tarjeta de registro de tiempo total. */
const TARJETA_HEADERS = [
  'ID', 'Apellido', 'Nombre', 'Nombre completo', 'Departamento', 'Fecha', 'Día laborable',
  'Horario', 'Fecha de inicio del trabajo', 'Hora de inicio del trabajo',
  'Fecha final del trabajo', 'Hora final del trabajo', 'Estado de asistencia',
  'Fecha de fichaje a la entrada', 'Hora de fichaje a la entrada', 'Fuente de fichaje de entrada',
  'Dispositivo de fichaje de entrada', 'Área de fichaje de entrada', 'Fecha de fichaje a la salida',
  'Hora de fichaje a la salida', 'Fuente de fichaje de salida', 'Horas trabajadas',
  'Duración de las horas extras', 'Tipo de permiso', 'Dispositivo de fichaje de salida',
  'Área de fichaje de salida', 'Duración de ausencia', 'Duración del retraso',
  'Duración de salida anticipada', 'Duración de la pausa', 'Duración de permiso laboral',
  'Duración de las horas extra del día laboral', 'Duración de las horas extra del fin de semana',
] as const;

/**
 * Fila de incidencias (export/preview ERP):
 * CVE_EMPL, CVE_INC, FECHINC, CANTINC, OBSINC.
 * Una fila por día/permiso de origen. CANTINC = 1.
 */
export interface TarjetaIncidenciaRow {
  /** CVE_EMPL */
  id: string;
  /** CVE_INC (vacía si no hay match de catálogo). */
  clave: string;
  /** FECHINC */
  fecha: string;
  /** CANTINC: siempre 1 por fila de origen. */
  cantinc: string;
  /** OBSINC: opcional; vacío por ahora. */
  obsinc: string;
  /** Texto de permiso (UI). */
  tipoPermiso: string;
}

export interface TarjetaResumenRow {
  id: string;
  fecha: string;
  concepto: string;
  cantidad: string;
}

export interface TarjetaVacacionesRow {
  empleado: string;
  fecha: string;
  dias: number;
  prima: number;
  observaciones: string;
}

export type TarjetaIncidenciaCatalogEntry = {
  clave: string;
  /** Nombre canónico del catálogo amarillo (no se reescribe). */
  nombre: string;
  /** Nombres alternos del Excel que mapean a la misma clave. */
  aliases?: readonly string[];
};

/** Catálogo amarillo de incidencias. Nombres exactos + aliases opcionales. */
const TARJETA_INCIDENCIA_BASE: ReadonlyArray<TarjetaIncidenciaCatalogEntry> = [
  { clave: '1', nombre: 'Falta no justificada' },
  { clave: '2', nombre: 'Permiso sin goce de sueldo' },
  { clave: '3', nombre: 'Permiso con goce de sueldo' },
  { clave: '4', nombre: 'Incapacidad - enfermedad general' },
  { clave: '5', nombre: 'Incapacidad - riesgo de trabajo' },
  { clave: '6', nombre: 'Incapacidad - maternidad' },
  { clave: '7', nombre: 'Retardos' },
  { clave: '13', nombre: 'Prima dominical' },
  { clave: '14', nombre: 'Dia de descanso laborado',aliases: ['14 DIA DE DESCANSO LABORADO'] },
  { clave: '15', nombre: 'Dia de descanso obligatorio laborado' },
  { clave: '16', nombre: 'Pension alimenticia' },
  {
    clave: '17',
    nombre: 'Vacaciones disfrutadas',
    aliases: ['17 VACACIONES DISFRUTADAS', 'VACACIONES'],
  },
  {
    clave: '18',
    nombre: 'Septimo dia',
    aliases: ['18 SEPTIMO DÍA'],
  },
  { clave: '19', nombre: 'Falta por sancion' },
  { clave: '20', nombre: 'Vacaciones trabajadas' },
  { clave: '23', nombre: 'Permiso por paternidad' },
];

export const TARJETA_INCIDENCIA_CATALOG: ReadonlyArray<TarjetaIncidenciaCatalogEntry> =
  TARJETA_INCIDENCIA_BASE.map((item) => ({
    ...item,
    aliases: [...new Set([
      `${item.clave} ${item.nombre.toUpperCase()}`,
      ...(item.aliases ?? []),
    ])],
  }));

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

const MONTHS_ES: Record<string, number> = {
  ene: 1,
  feb: 2,
  mar: 3,
  abr: 4,
  may: 5,
  jun: 6,
  jul: 7,
  ago: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dic: 12,
};

@Injectable({ providedIn: 'root' })
export class ExcelConverterService {
  async parseFile(file: File): Promise<ConversionResult> {
    const matrix = await this.readSheetMatrix(file);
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

    return this.applyMidnightSalidaAdjustment(
      this.applyOvernightSalidaCap(this.convertRows(rawRows, headerRowIndex + 2)),
    );
  }

  /**
   * Legacy payroll / "nómina" weekly export:
   * EMP row: col3=empleado (CVE_EMPL), col4=nombre
   * DAY row: col4=`Mi 25-Nov-26`, col5=Ent., col8=Sal.
   */
  async parseNominaFile(file: File): Promise<ConversionResult> {
    // cellDates:false keeps Ent./Sal. as Excel time serials (fractions of day)
    const matrix = await this.readSheetMatrix(file, false);
    return this.applyMidnightSalidaAdjustment(
      this.applyOvernightSalidaCap(this.convertNominaMatrix(matrix)),
    );
  }

  /**
   * Lee "Tarjeta de registro de tiempo total" tal cual:
   * conserva el bloque de título y muestra las columnas reales de la hoja.
   * Rechaza High Link, Checador viejo u otros formatos.
   */
  async parseTarjetaFile(file: File): Promise<TarjetaSheetView> {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) {
      throw new Error('El archivo no contiene hojas.');
    }
    const sheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json<(string | number | Date | boolean | null)[]>(
      sheet,
      {
        header: 1,
        defval: '',
        raw: false,
      },
    );
    const textRows = matrix.map((row) => (row ?? []).map((cell) => this.tarjetaCellText(cell)));
    const headerIndex = textRows.findIndex((row) => row.filter(Boolean).length >= 3);

    if (headerIndex < 0) {
      throw new TarjetaFormatError();
    }

    const rawHeaders = textRows[headerIndex] ?? [];
    let lastHeader = rawHeaders.length - 1;
    while (lastHeader >= 0 && !rawHeaders[lastHeader]) {
      lastHeader -= 1;
    }
    const headers = rawHeaders.slice(0, lastHeader + 1);
    const allowedHeaders = new Set(TARJETA_HEADERS.map((header) => this.normalizeHeader(header)));
    const seenHeaders = new Set<string>();
    const unexpected: string[] = [];
    const duplicates: string[] = [];
    headers.forEach((header, index) => {
      const normalized = this.normalizeHeader(header);
      if (!normalized) {
        if (textRows.slice(headerIndex + 1).some((row) => !!row[index])) {
          unexpected.push(`columna ${index + 1} sin encabezado`);
        }
      } else {
        if (!allowedHeaders.has(normalized)) unexpected.push(header);
        if (seenHeaders.has(normalized)) duplicates.push(header);
        seenHeaders.add(normalized);
      }
    });
    for (let index = lastHeader + 1; index < rawHeaders.length; index++) {
      if (textRows.slice(headerIndex + 1).some((row) => !!row[index])) {
        unexpected.push(`columna ${index + 1} sin encabezado`);
      }
    }
    if (unexpected.length || duplicates.length) {
      const details = [
        unexpected.length ? `Columnas adicionales no reconocidas: ${unexpected.join(', ')}` : '',
        duplicates.length ? `Columnas duplicadas: ${duplicates.join(', ')}` : '',
      ].filter(Boolean);
      throw new TarjetaFormatError(`Archivo incorrecto. ${details.join('. ')}.`);
    }
    const preamble = textRows
      .slice(0, headerIndex)
      .map((row) => row.filter(Boolean).join(' · '))
      .filter(Boolean);
    const rows = textRows
      .slice(headerIndex + 1)
      .filter((row) => row.some(Boolean))
      .map((row) => headers.map((_, index) => row[index] ?? ''));

    const view: TarjetaSheetView = { sheetName, preamble, headers, rows };
    if (!this.isTarjetaFormat(view)) {
      const required = ['ID', 'Fecha', 'Hora de fichaje a la entrada', 'Hora de fichaje a la salida', 'Tipo de permiso'];
      const missing = required.filter((name) => this.findTarjetaColumn(headers, name) < 0);
      throw new TarjetaFormatError(`Archivo incorrecto. Faltan columnas: ${missing.join(', ')}.`);
    }
    return view;
  }

  /** Columnas mínimas de fichaje + permiso (no título ni nombre de archivo). */
  private isTarjetaFormat(view: TarjetaSheetView): boolean {
    const required = [
      'id',
      'fecha',
      'hora de fichaje a la entrada',
      'hora de fichaje a la salida',
      'tipo de permiso',
    ];
    return required.every((name) => this.findTarjetaColumn(view.headers, name) >= 0);
  }

  /**
   * Asistencia ERP desde la tarjeta (alineado a High Link):
   * - Fichajes reales; faltante se rellena con Hora de inicio/final del trabajo (`rellenado`).
   * - Sin entrada ni salida → no hay filas de asistencia ese día.
   * - Entrada real >15 min después de Hora de inicio → igual se exporta asistencia; Retardos/7 va a incidencias.
   * - Luego overnight / 11:59 (mismos helpers que High Link).
   */
  convertTarjetaAttendance(view: TarjetaSheetView): ConversionResult {
    const idIdx = this.findTarjetaColumn(view.headers, 'id');
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    const entradaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la entrada');
    const salidaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la salida');
    const horaInicioIdx = this.findTarjetaColumn(view.headers, 'hora de inicio del trabajo');
    const horaFinalIdx = this.findTarjetaColumn(view.headers, 'hora final del trabajo');
    const rows: ErpRow[] = [];
    const issues: ConversionIssue[] = [];

    view.rows.forEach((row, index) => {
      const rowNumber = index + 1;
      const employeeId = idIdx >= 0 ? this.asText(row[idIdx]) : '';
      const fecha = fechaIdx >= 0 ? row[fechaIdx] : '';
      const entradaRaw = entradaIdx >= 0 ? row[entradaIdx] : '';
      const salidaRaw = salidaIdx >= 0 ? row[salidaIdx] : '';
      const horaInicioRaw = horaInicioIdx >= 0 ? row[horaInicioIdx] : '';
      const horaFinalRaw = horaFinalIdx >= 0 ? row[horaFinalIdx] : '';

      if (!employeeId) {
        issues.push({
          rowNumber,
          employeeId: '',
          employeeName: '',
          message: 'Falta ID del empleado; se omitió la fila completa.',
        });
        return;
      }

      const entradaPunch = this.normalizeToErpFecha(entradaRaw, fecha);
      const salidaPunch = this.normalizeToErpFecha(salidaRaw, fecha);

      // Ambos vacíos/`--` → sin asistencia (permisos van por incidencias).
      if (!entradaPunch && !salidaPunch) {
        return;
      }

      // Ambas checadas reales.
      if (entradaPunch && salidaPunch) {
        rows.push(this.buildErpRow(employeeId, entradaPunch, 'ENTRADA'));
        rows.push(this.buildErpRow(employeeId, salidaPunch, 'SALIDA'));
        return;
      }

      // Solo entrada → rellenar salida con Hora final (como High Link).
      if (entradaPunch && !salidaPunch) {
        const salidaFilled = this.normalizeToErpFecha(horaFinalRaw, fecha);
        if (salidaFilled) {
          rows.push(this.buildErpRow(employeeId, entradaPunch, 'ENTRADA'));
          rows.push(
            this.buildErpRow(employeeId, salidaFilled, 'SALIDA', { rellenado: true }),
          );
          issues.push({
            rowNumber,
            employeeId,
            employeeName: employeeId,
            message: 'Sin fichaje de salida: se usó Hora final del trabajo para SALIDA.',
          });
          return;
        }
        rows.push(this.buildErpRow(employeeId, entradaPunch, 'ENTRADA'));
        issues.push({
          rowNumber,
          employeeId,
          employeeName: employeeId,
          message: 'Se exportó ENTRADA. Falta SALIDA y Hora final del trabajo para rellenarla.',
        });
        return;
      }

      // Solo salida → rellenar entrada con Hora de inicio (como High Link).
      const entradaFilled = this.normalizeToErpFecha(horaInicioRaw, fecha);
      if (salidaPunch && entradaFilled) {
        rows.push(
          this.buildErpRow(employeeId, entradaFilled, 'ENTRADA', { rellenado: true }),
        );
        rows.push(this.buildErpRow(employeeId, salidaPunch, 'SALIDA'));
        issues.push({
          rowNumber,
          employeeId,
          employeeName: employeeId,
          message: 'Sin fichaje de entrada: se usó Hora de inicio del trabajo para ENTRADA.',
        });
        return;
      }

      if (salidaPunch) rows.push(this.buildErpRow(employeeId, salidaPunch, 'SALIDA'));
      issues.push({
        rowNumber,
        employeeId,
        employeeName: employeeId,
        message: 'Se exportó SALIDA. Falta ENTRADA y Hora de inicio del trabajo para rellenarla.',
      });
    });

    return this.applyMidnightSalidaAdjustment(
      this.applyOvernightSalidaCap({
        rows,
        issues,
        sourceRowCount: view.rows.length,
      }),
    );
  }

  /**
   * Incidencias: Tipo de permiso → catálogo, más Retardos (clave 7) si entrada >15 min tarde.
   * DESCANSO laborado incluye 14 y 18. Si es domingo o viene como permiso 14, incluye 13.
   * Sin fichaje entrada ni salida → CVE_INC 1 (falta), salvo Tipo de permiso o Horario DESCANSO.
   * Una fila por día/permiso de origen. CANTINC = 1. Sin agrupar.
   */
  convertTarjetaIncidencias(
    view: TarjetaSheetView,
    onRow?: (index: number, incidencias: TarjetaIncidenciaRow[]) => void,
  ): TarjetaIncidenciaRow[] {
    const idIdx = this.findTarjetaColumn(view.headers, 'id');
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    const permisoIdx = this.findTarjetaColumn(view.headers, 'tipo de permiso');
    const horarioIdx = this.findTarjetaColumn(view.headers, 'horario');
    const entradaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la entrada');
    const salidaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la salida');
    const horaInicioIdx = this.findTarjetaColumn(view.headers, 'hora de inicio del trabajo');
    const catalog = this.buildTarjetaIncidenciaLookup();

    const rows: TarjetaIncidenciaRow[] = [];

    for (const [index, row] of view.rows.entries()) {
      const first = rows.length;
      const id = idIdx >= 0 ? this.asText(row[idIdx]) : '';
      const fecha = fechaIdx >= 0 ? this.asText(row[fechaIdx]) : '';
      const fechaRaw = fechaIdx >= 0 ? row[fechaIdx] : '';
      const entradaRaw = entradaIdx >= 0 ? row[entradaIdx] : '';
      const salidaRaw = salidaIdx >= 0 ? row[salidaIdx] : '';
      const horaInicioRaw = horaInicioIdx >= 0 ? row[horaInicioIdx] : '';
      const late = this.isTarjetaLateEntrada(entradaRaw, horaInicioRaw, fechaRaw);
      const entradaPunch = this.normalizeToErpFecha(entradaRaw, fechaRaw);
      const salidaPunch = this.normalizeToErpFecha(salidaRaw, fechaRaw);
      const horario = horarioIdx >= 0 ? this.asText(row[horarioIdx]) : '';
      const isDescanso = this.isTarjetaHorarioDescanso(horario);
      const descansoLaborado = isDescanso && (!!entradaPunch || !!salidaPunch);

      const tipoPermiso = permisoIdx >= 0 ? this.asText(row[permisoIdx]) : '';
      const hasPermiso = !!tipoPermiso && !this.isMissingToken(tipoPermiso);
      const permisoClave = hasPermiso ? this.resolveTarjetaIncidenciaClave(tipoPermiso, catalog) : '';
      if (hasPermiso) {
        const isRetardosPermiso = this.normalizeIncidenciaName(tipoPermiso) === 'retardos';
        // Evita duplicar Retardos si ya sale por la regla de >15 min.
        if (!(late && isRetardosPermiso) && !(descansoLaborado && ['14', '18'].includes(permisoClave))) {
          rows.push({
            id,
            clave: permisoClave,
            fecha,
            cantinc: '1',
            obsinc: '',
            tipoPermiso,
          });
        }
      }

      if (late) {
        rows.push({
          id,
          clave: '7',
          fecha,
          cantinc: '1',
          obsinc: '',
          tipoPermiso: 'Retardos',
        });
      }

      if (descansoLaborado) {
        rows.push({
          id,
          clave: '14',
          fecha,
          cantinc: '1',
          obsinc: '',
          tipoPermiso: '14 DIA DE DESCANSO LABORADO',
        });
      }

      if ((isDescanso || permisoClave === '14') && (permisoClave !== '18' || descansoLaborado)) {
        rows.push({
          id,
          clave: '18',
          fecha,
          cantinc: '1',
          obsinc: '',
          tipoPermiso: '18 SEPTIMO DÍA',
        });
      }

      const fechaDia = this.parseFlexibleDate(fecha);
      if (permisoClave === '14' || (descansoLaborado && fechaDia?.getDay() === 0 && permisoClave !== '13')) {
        rows.push({
          id,
          clave: '13',
          fecha,
          cantinc: '1',
          obsinc: '',
          tipoPermiso: '13 PRIMA DOMINICAL',
        });
      }

      // Falta no justificada: sin checadas, sin Tipo de permiso y sin Horario DESCANSO.
      if (!entradaPunch && !salidaPunch && !hasPermiso && !isDescanso) {
        rows.push({
          id,
          clave: '1',
          fecha,
          cantinc: '1',
          obsinc: '',
          tipoPermiso: 'Falta no justificada',
        });
      }
      onRow?.(index, rows.slice(first));
    }

    // UI + export: CVE_EMPL, luego FECHINC ascendente (emp1 19, emp1 20, emp2 19).
    rows.sort((a, b) => {
      const byEmpl = a.id.localeCompare(b.id, undefined, {
        numeric: true,
        sensitivity: 'base',
      });
      if (byEmpl !== 0) return byEmpl;
      const ta = this.parseFlexibleDate(a.fecha)?.getTime() ?? Number.POSITIVE_INFINITY;
      const tb = this.parseFlexibleDate(b.fecha)?.getTime() ?? Number.POSITIVE_INFINITY;
      return ta - tb;
    });
    return rows;
  }

  /** Columna Horario de origen: valor DESCANSO (case/espacios ignorados). */
  private isTarjetaHorarioDescanso(horario: string): boolean {
    if (!horario || this.isMissingToken(horario)) return false;
    return this.normalizeIncidenciaName(horario) === 'descanso';
  }

  /** Entrada real >15 minutos después de Hora de inicio (estricto). Sin punch o sin horario → false. */
  private isTarjetaLateEntrada(
    entradaRaw: unknown,
    horaInicioRaw: unknown,
    fecha: unknown,
  ): boolean {
    const entrada = this.normalizeToErpFecha(entradaRaw, fecha);
    const inicio = this.normalizeToErpFecha(horaInicioRaw, fecha);
    if (!entrada || !inicio) return false;
    const ep = this.parseErpFechaToParts(entrada);
    const ip = this.parseErpFechaToParts(inicio);
    if (!ep || !ip) return false;
    // toMinutesOfDay returns seconds since midnight.
    return this.toMinutesOfDay(ep) - this.toMinutesOfDay(ip) > 15 * 60;
  }

  /**
   * Tabla de origen (UI): si se rellenó entrada/salida desde el horario,
   * muestra ese valor en la celda de fichaje y marca `filled` para resaltar en amarillo.
   * No aplica cuando faltan ambos fichajes.
   */
  buildTarjetaOrigenDisplay(view: TarjetaSheetView): TarjetaOrigenDisplayRow[] {
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    const entradaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la entrada');
    const salidaIdx = this.findTarjetaColumn(view.headers, 'hora de fichaje a la salida');
    const horaInicioIdx = this.findTarjetaColumn(view.headers, 'hora de inicio del trabajo');
    const horaFinalIdx = this.findTarjetaColumn(view.headers, 'hora final del trabajo');
    const permisoIdx = this.findTarjetaColumn(view.headers, 'tipo de permiso');
    const permisosPorFila = new Map<number, TarjetaIncidenciaRow[]>();
    if (permisoIdx >= 0) {
      this.convertTarjetaIncidencias(view, (index, incidencias) => permisosPorFila.set(index, incidencias));
    }
    const catalog = this.buildTarjetaIncidenciaLookup();

    return view.rows.map((row, index) => {
      const cells = [...row];
      const filled = cells.map(() => false);
      if (permisoIdx >= 0) {
        const original = row[permisoIdx] ?? '';
        const claveOriginal = this.resolveTarjetaIncidenciaClave(original, catalog);
        const vistos = new Set(claveOriginal ? [claveOriginal] : []);
        const adicionales: string[] = [];
        for (const incidencia of permisosPorFila.get(index) ?? []) {
          if (!incidencia.clave || vistos.has(incidencia.clave)) continue;
          vistos.add(incidencia.clave);
          const nombre = TARJETA_INCIDENCIA_CATALOG.find((item) => item.clave === incidencia.clave)?.nombre;
          adicionales.push(`${incidencia.clave} ${(nombre ?? incidencia.tipoPermiso).toUpperCase()}`);
        }
        if (adicionales.length) {
          cells[permisoIdx] = [
            ...(!this.isMissingToken(original) ? [original] : []),
            ...adicionales,
          ].join(' | ');
          filled[permisoIdx] = true;
        }
      }
      const fecha = fechaIdx >= 0 ? row[fechaIdx] : '';
      const entradaRaw = entradaIdx >= 0 ? row[entradaIdx] : '';
      const salidaRaw = salidaIdx >= 0 ? row[salidaIdx] : '';
      const horaInicioRaw = horaInicioIdx >= 0 ? row[horaInicioIdx] : '';
      const horaFinalRaw = horaFinalIdx >= 0 ? row[horaFinalIdx] : '';

      const entradaPunch = this.normalizeToErpFecha(entradaRaw, fecha);
      const salidaPunch = this.normalizeToErpFecha(salidaRaw, fecha);
      if (!entradaPunch && !salidaPunch) {
        return { cells, filled };
      }

      if (entradaPunch && !salidaPunch && salidaIdx >= 0) {
        const salidaFilled = this.normalizeToErpFecha(horaFinalRaw, fecha);
        if (salidaFilled) {
          const display = this.asText(horaFinalRaw) || this.erpTimeDisplay(salidaFilled);
          cells[salidaIdx] = display;
          filled[salidaIdx] = true;
        }
      }

      if (!entradaPunch && salidaPunch && entradaIdx >= 0) {
        const entradaFilled = this.normalizeToErpFecha(horaInicioRaw, fecha);
        if (entradaFilled) {
          const display = this.asText(horaInicioRaw) || this.erpTimeDisplay(entradaFilled);
          cells[entradaIdx] = display;
          filled[entradaIdx] = true;
        }
      }

      return { cells, filled };
    });
  }

  /** Hora corta desde FECHA ERP para mostrar en origen. */
  private erpTimeDisplay(erpFecha: string): string {
    const parts = this.parseErpFechaToParts(erpFecha);
    if (!parts) return erpFecha;
    const h24 = parts.hour;
    const hh = String(h24).padStart(2, '0');
    const mm = String(parts.minute).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  /**
   * Incidencias AlphaERP (BIFF5):
   * CVE_EMPL carácter, CVE_INC numérico, FECHINC fecha Excel, CANTINC numérico.
   */
  buildTarjetaIncidenciasWorkbook(rows: TarjetaIncidenciaRow[]) {
    const headers = ['CVE_EMPL', 'CVE_INC', 'FECHINC', 'CANTINC'];
    const formats = ['@', '0', 'm/d/yy', '0'];
    const worksheet: XLSX.WorkSheet = {};
    headers.forEach((header, c) => {
      worksheet[XLSX.utils.encode_cell({ r: 0, c })] = { t: 's', v: header, z: formats[c] };
    });
    rows.forEach((row, index) => {
      const r = index + 1;
      // CVE_EMPL — carácter
      worksheet[XLSX.utils.encode_cell({ r, c: 0 })] = {
        t: 's',
        v: this.clip(row.id, 10),
        z: '@',
      };
      // CVE_INC — numérico (vacío si no hay clave)
      const claveNum = Number(String(row.clave).trim());
      if (Number.isFinite(claveNum) && String(row.clave).trim() !== '') {
        worksheet[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 'n', v: claveNum, z: '0' };
      } else {
        worksheet[XLSX.utils.encode_cell({ r, c: 1 })] = { t: 's', v: '', z: '@' };
      }
      // FECHINC — celda fecha Excel (serial + formato), no texto suelto
      const fechaCell = this.tarjetaFechincCell(row.fecha);
      worksheet[XLSX.utils.encode_cell({ r, c: 2 })] = fechaCell;
      // CANTINC — numérico
      const cant = Number(String(row.cantinc).trim());
      worksheet[XLSX.utils.encode_cell({ r, c: 3 })] = {
        t: 'n',
        v: Number.isFinite(cant) ? cant : 1,
        z: '0',
      };
    });
    worksheet['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: rows.length, c: headers.length - 1 },
    });
    worksheet['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 14 }, { wch: 10 }];
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Hoja1');
    return workbook;
  }

  /** Genera una fila por empleado y día de vacaciones disfrutadas. */
  convertTarjetaVacaciones(
    incidencias: TarjetaIncidenciaRow[],
    view: TarjetaSheetView,
  ): TarjetaVacacionesRow[] {
    const idIdx = this.findTarjetaColumn(view.headers, 'id');
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    const horarioIdx = this.findTarjetaColumn(view.headers, 'horario');
    const descansos = new Set<string>();
    if (idIdx >= 0 && fechaIdx >= 0 && horarioIdx >= 0) {
      for (const row of view.rows) {
        if (this.isTarjetaHorarioDescanso(row[horarioIdx] ?? '')) {
          descansos.add(JSON.stringify([this.asText(row[idIdx]), this.asText(row[fechaIdx])]));
        }
      }
    }
    const dias = new Map<string, Map<number, string>>();
    for (const row of incidencias) {
      if (row.clave !== '17' || !row.id) continue;
      if (descansos.has(JSON.stringify([row.id, row.fecha]))) continue;
      const date = this.parseFlexibleDate(row.fecha);
      if (!date || Number.isNaN(date.getTime())) continue;
      const day = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
      const employeeDays = dias.get(row.id) ?? new Map<number, string>();
      employeeDays.set(day, row.fecha);
      dias.set(row.id, employeeDays);
    }
    const result: TarjetaVacacionesRow[] = [];
    for (const [empleado, employeeDays] of dias) {
      for (const [, fecha] of [...employeeDays].sort(([a], [b]) => a - b)) {
        result.push({ empleado, fecha, dias: 1, prima: 1, observaciones: '' });
      }
    }
    return result;
  }

  downloadTarjetaVacaciones(rows: TarjetaVacacionesRow[], filename: string): void {
    const sheet: XLSX.WorkSheet = {};
    ['EMP_VACAC', 'FEDE_VACAC', 'DD_VACAC', 'PM_VACAC', 'OBS_VACAC'].forEach((header, c) => {
      sheet[XLSX.utils.encode_cell({ r: 0, c })] = { t: 's', v: header };
    });
    rows.forEach((row, index) => {
      const r = index + 1;
      sheet[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: this.clip(row.empleado, 10), z: '@' };
      sheet[XLSX.utils.encode_cell({ r, c: 1 })] = this.tarjetaFechincCell(row.fecha);
      sheet[XLSX.utils.encode_cell({ r, c: 2 })] = { t: 'n', v: row.dias, z: '0' };
      sheet[XLSX.utils.encode_cell({ r, c: 3 })] = { t: 'n', v: row.prima, z: '0.00' };
      sheet[XLSX.utils.encode_cell({ r, c: 4 })] = { t: 's', v: row.observaciones, z: '@' };
    });
    sheet['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length, c: 4 } });
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Hoja1');
    XLSX.writeFile(workbook, filename, { bookType: 'biff5', bookSST: false });
  }

  /** Lee tiempo extra únicamente cuando la tarjeta incluye una columna explícita. */
  convertTarjetaTiempoExtra(view: TarjetaSheetView): TarjetaResumenRow[] {
    const idIdx = this.findTarjetaColumn(view.headers, 'id');
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    const extraIdx = ['Duración de las horas extras', 'tiempo extra', 'horas extra', 'horas extras'].map((name) =>
      this.findTarjetaColumn(view.headers, name),
    ).find((index) => index >= 0) ?? -1;
    if (idIdx < 0 || fechaIdx < 0 || extraIdx < 0) return [];
    return view.rows.flatMap((row) => {
      const id = this.asText(row[idIdx]);
      const fecha = this.asText(row[fechaIdx]);
      const cantidad = this.asText(row[extraIdx]);
      const horas = this.duracionExtraEnHoras(cantidad);
      if (!id || !fecha || horas === null || horas <= 0) return [];
      const horasRedondeadas = Math.round(horas * 100) / 100;
      if (horasRedondeadas <= 0) return [];
      return [{ id, fecha, concepto: 'Tiempo extra', cantidad: horasRedondeadas.toFixed(2) }];
    });
  }

  /** Convierte horas:minutos[:segundos] a horas decimales. */
  private duracionExtraEnHoras(value: string): number | null {
    const text = value.trim();
    const duration = /^(\d+):(\d{2})(?::(\d{2}))?$/.exec(text);
    if (duration) {
      const minutes = Number(duration[2]);
      const seconds = Number(duration[3] ?? 0);
      if (minutes >= 60 || seconds >= 60) return null;
      return Math.round((Number(duration[1]) + minutes / 60 + seconds / 3600) * 1e6) / 1e6;
    }
    if (!/^\d+(?:[.,]\d+)?$/.test(text)) return null;
    const hours = Number(text.replace(',', '.'));
    return Number.isFinite(hours) ? hours : null;
  }

  /** Exporta la plantilla Horasextra.xls. */
  downloadTarjetaResumen(rows: TarjetaResumenRow[], filename: string): void {
    const sheet: XLSX.WorkSheet = {};
    ['cve_empl', 'fech_hexd', 'hrs_ext'].forEach((header, c) => {
      sheet[XLSX.utils.encode_cell({ r: 0, c })] = { t: 's', v: header };
    });
    rows.forEach((row, index) => {
      const r = index + 1;
      sheet[XLSX.utils.encode_cell({ r, c: 0 })] = { t: 's', v: this.clip(row.id, 10), z: '@' };
      sheet[XLSX.utils.encode_cell({ r, c: 1 })] = this.tarjetaFechincCell(row.fecha);
      sheet[XLSX.utils.encode_cell({ r, c: 2 })] = {
        t: 'n',
        v: Math.round(Number(row.cantidad) * 100) / 100,
        z: '0.00',
      };
    });
    sheet['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rows.length, c: 2 } });
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, 'Hoja1');
    XLSX.writeFile(workbook, filename, { bookType: 'biff5', bookSST: false });
  }

  /** FECHINC como fecha Excel (número serial + z fecha). Fallback texto si no parsea. */
  private tarjetaFechincCell(fecha: string): XLSX.CellObject {
    const parsed = this.parseFlexibleDate(fecha);
    if (parsed && !Number.isNaN(parsed.getTime())) {
      const serial = this.dateToExcelSerial(parsed);
      return { t: 'n', v: serial, z: 'm/d/yy' };
    }
    return { t: 's', v: this.cleanText(fecha), z: '@' };
  }

  /** Serial de fecha Excel (época 1899-12-30, día local sin hora). */
  private dateToExcelSerial(date: Date): number {
    const utc = Date.UTC(date.getFullYear(), date.getMonth(), date.getDate());
    const epoch = Date.UTC(1899, 11, 30);
    return (utc - epoch) / 86400000;
  }

  /** Excel 5.0/95 (BIFF5 / .xls), igual que asistencia High Link / Tarjeta. */
  downloadTarjetaIncidencias(
    rows: TarjetaIncidenciaRow[],
    filename = 'tarjeta-incidencias.xls',
  ): void {
    const workbook = this.buildTarjetaIncidenciasWorkbook(rows);
    // bookSST:true con biff5 genera .xls corrupto en SheetJS 0.18.x.
    XLSX.writeFile(workbook, filename, {
      bookType: 'biff5',
      bookSST: false,
    });
  }

  private findTarjetaColumn(headers: string[], expected: string): number {
    const want = this.normalizeHeader(expected);
    return headers.findIndex((header) => this.normalizeHeader(header) === want);
  }

  /** Case-insensitive; ignora espacios extra. No reescribe el nombre original. */
  private normalizeIncidenciaName(value: string): string {
    return value.normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().replace(/\s+/g, ' ');
  }

  private resolveTarjetaIncidenciaClave(value: string, catalog: Map<string, string>): string {
    const normalized = this.normalizeIncidenciaName(value);
    const match = catalog.get(normalized);
    if (match) return match;
    const explicit = /^(\d+)(?:\s|$)/.exec(normalized)?.[1];
    return explicit && TARJETA_INCIDENCIA_CATALOG.some((item) => item.clave === explicit)
      ? explicit : '';
  }

  /** Nombre canónico + aliases → clave. */
  private buildTarjetaIncidenciaLookup(): Map<string, string> {
    const catalog = new Map<string, string>();
    for (const item of TARJETA_INCIDENCIA_CATALOG) {
      catalog.set(this.normalizeIncidenciaName(item.nombre), item.clave);
      catalog.set(this.normalizeIncidenciaName(`${item.clave} ${item.nombre}`), item.clave);
      for (const alias of item.aliases ?? []) {
        catalog.set(this.normalizeIncidenciaName(alias), item.clave);
      }
    }
    return catalog;
  }

  private async readSheetMatrix(
    file: File,
    cellDates = true,
  ): Promise<(string | number | Date | boolean | null)[][]> {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) {
      throw new Error('El archivo no contiene hojas.');
    }
    const sheet = workbook.Sheets[sheetName];
    return XLSX.utils.sheet_to_json<(string | number | Date | boolean | null)[]>(sheet, {
      header: 1,
      defval: '',
      raw: true,
    });
  }

  convertNominaMatrix(
    matrix: (string | number | Date | boolean | null)[][],
  ): ConversionResult {
    const rows: ErpRow[] = [];
    const issues: ConversionIssue[] = [];
    const nominaPreview: NominaPreviewRow[] = [];
    let currentEmpId = '';
    let currentEmpName = '';
    let sourceDays = 0;

    matrix.forEach((raw, index) => {
      const rowNumber = index + 1;
      const cells = raw ?? [];
      const c0 = this.cellPlainText(cells[0]);
      const c3 = this.cellPlainText(cells[3]);
      const c4 = this.cellPlainText(cells[4]);
      const entRaw = cells[5];
      const salRaw = cells[8];

      if (this.isNominaEmployeeRow(c0, c3, c4)) {
        currentEmpId = c3;
        currentEmpName = c4;
        return;
      }

      const dayDate = this.parseNominaDayLabel(c4);
      if (!dayDate) return;

      const ent = this.parseNominaTime(entRaw);
      const sal = this.parseNominaTime(salRaw);
      const diaLabel = c4;
      const entradaDisplay = ent ? this.formatNominaTime(ent) : '—';
      const incidencia = this.parseNominaIncidencia(c0);

      // Sin punch: Descanso/Permiso/Vacaciones/etc. sin intención de trabajo → no rellenar.
      if (!ent && !sal) {
        const tip = incidencia
          ? `${incidencia.label}: sin Ent. ni Sal.; no se exporta.`
          : 'Sin Ent. ni Sal. y sin motivo en col. A; no se exporta.';
        nominaPreview.push({
          rowNumber,
          status: 'omitted',
          tooltip: tip,
          id: currentEmpId || '—',
          nombre: currentEmpName || '—',
          dia: diaLabel,
          entrada: '—',
          salida: '—',
          entradaMissing: true,
          salidaMissing: true,
          entradaFilled: false,
          salidaFilled: false,
          nightShiftRolled: false,
          incidencia: incidencia?.key ?? null,
          incidenciaLabel: incidencia?.label ?? null,
        });
        return;
      }

      sourceDays += 1;
      if (!currentEmpId) {
        const tip = 'Día con horario sin empleado activo; omitido.';
        issues.push({
          rowNumber,
          employeeId: '',
          employeeName: currentEmpName || '(sin empleado)',
          message: tip,
        });
        nominaPreview.push({
          rowNumber,
          status: 'omitted',
          tooltip: tip,
          id: '—',
          nombre: currentEmpName || '—',
          dia: diaLabel,
          entrada: entradaDisplay,
          salida: sal ? this.formatNominaTime(sal) : '—',
          entradaMissing: !ent,
          salidaMissing: !sal,
          entradaFilled: false,
          salidaFilled: false,
          nightShiftRolled: false,
        });
        return;
      }

      // Hay un punch y falta el otro → rellenar por proximidad de turno
      // (incluye Descanso/Permiso/Vacaciones con punch: hay intención de trabajo).
      let effectiveEnt = ent;
      let effectiveSal = sal;
      let entradaFilled = false;
      let salidaFilled = false;
      let shiftPattern: NominaShiftPattern | null = null;
      const tipParts: string[] = [];

      if (ent && !sal) {
        const filled = this.fillNominaSalidaFromEntrada(dayDate, ent);
        effectiveSal = filled.sal;
        salidaFilled = true;
        shiftPattern = filled.pattern;
        tipParts.push(
          `Falta Sal.: rellenada (${this.describeNominaShiftPattern(filled.pattern)}). Usuario rellenado.`,
        );
      } else if (sal && !ent) {
        const filled = this.fillNominaEntradaFromSalida(dayDate, sal);
        effectiveEnt = filled.ent;
        entradaFilled = true;
        shiftPattern = filled.pattern;
        tipParts.push(
          `Falta Ent.: rellenada (${this.describeNominaShiftPattern(filled.pattern)}). Usuario rellenado.`,
        );
      }

      let nightShiftRolled = false;
      let salidaErp: string | null = null;
      let entradaErp: string | null = null;

      if (effectiveEnt) {
        const entrada = this.combineNominaDateTime(dayDate, effectiveEnt);
        entradaErp = this.formatErpFecha(entrada);
        rows.push(
          this.buildErpRow(currentEmpId, entradaErp, 'ENTRADA', {
            rellenado: entradaFilled,
          }),
        );
      }

      if (effectiveSal) {
        let salidaBase = new Date(dayDate.getTime());
        // Turno nocturno: Sal. más temprano que Ent. → día siguiente (ej. 7PM→2AM).
        // Si ese día siguiente es el día mayor del archivo, applyOvernightSalidaCap
        // lo baja a 11:59:00 PM del día de entrada.
        if (
          effectiveEnt &&
          effectiveSal.h * 60 + effectiveSal.m < effectiveEnt.h * 60 + effectiveEnt.m
        ) {
          salidaBase.setDate(salidaBase.getDate() + 1);
          nightShiftRolled = true;
        }
        const salida = this.combineNominaDateTime(salidaBase, effectiveSal);
        salidaErp = this.formatErpFecha(salida);
        rows.push(
          this.buildErpRow(currentEmpId, salidaErp, 'SALIDA', {
            rellenado: salidaFilled,
          }),
        );
      }

      if (nightShiftRolled) {
        tipParts.push('Salida en madrugada (día siguiente respecto a la entrada).');
      }

      const status: NominaRowStatus = entradaFilled
        ? 'filled_entrada'
        : salidaFilled
          ? 'filled_salida'
          : 'complete';

      if (entradaFilled || salidaFilled) {
        issues.push({
          rowNumber,
          employeeId: currentEmpId,
          employeeName: currentEmpName,
          message: tipParts.join(' '),
        });
      }

      nominaPreview.push({
        rowNumber,
        status,
        tooltip: tipParts.length ? tipParts.join(' ') : null,
        id: currentEmpId,
        nombre: currentEmpName,
        dia: diaLabel,
        entrada: entradaErp ?? '—',
        salida: salidaErp ?? '—',
        entradaMissing: !ent,
        salidaMissing: !sal,
        entradaFilled,
        salidaFilled,
        nightShiftRolled,
        incidencia: incidencia?.key ?? null,
        incidenciaLabel: incidencia?.label ?? null,
        shiftPattern,
      });
    });

    if (!rows.length) {
      throw new Error('No se encontraron días con entrada/salida en Checador viejo.');
    }

    return {
      rows,
      issues,
      sourceRowCount: sourceDays,
      nominaPreview,
    };
  }

  private formatNominaTime(t: { h: number; m: number; s: number }): string {
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${pad(t.h)}:${pad(t.m)}:${pad(t.s)}`;
  }

  private cellPlainText(value: unknown): string {
    if (value == null || value === '') return '';
    if (value instanceof Date) return '';
    return String(value).trim();
  }

  private isNominaEmployeeRow(c0: string, c3: string, c4: string): boolean {
    return /^\d+$/.test(c0) && /^\d+$/.test(c3) && !!c4 && !this.parseNominaDayLabel(c4);
  }

  /**
   * Columna A del Checador viejo: Descanso, Permiso, Vacaciones, Incapacid., Falta.
   */
  private parseNominaIncidencia(
    value: string,
  ): { key: NominaIncidencia; label: string } | null {
    const raw = this.cellPlainText(value);
    if (!raw) return null;
    const n = raw
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/\./g, '')
      .trim();

    if (n.includes('descanso')) return { key: 'descanso', label: 'Descanso' };
    if (n.includes('permiso')) return { key: 'permiso', label: 'Permiso' };
    if (n.includes('vacacion')) return { key: 'vacaciones', label: 'Vacaciones' };
    if (n.includes('incapacid')) return { key: 'incapacidad', label: 'Incapacidad' };
    if (n === 'falta' || n.startsWith('falta')) return { key: 'falta', label: 'Falta' };
    return null;
  }

  /** Parses labels like `Mi 25-Nov-26`. */
  private parseNominaDayLabel(value: string): Date | null {
    const match = String(value)
      .trim()
      .match(/^[A-Za-zÁÉÍÓÚáéíóú]{2}\s+(\d{1,2})-([A-Za-z]{3})-(\d{2})$/);
    if (!match) return null;
    const day = Number(match[1]);
    const month = MONTHS_ES[match[2].toLowerCase()];
    let year = Number(match[3]);
    if (!month) return null;
    if (year < 100) year += 2000;
    const date = new Date(year, month - 1, day, 0, 0, 0);
    return Number.isNaN(date.getTime()) ? null : date;
  }

  /** Accepts `8:34`, Excel time serial (0–1), or Date. */
  private parseNominaTime(value: unknown): { h: number; m: number; s: number } | null {
    if (value == null || value === '') return null;

    if (typeof value === 'number' && Number.isFinite(value)) {
      // Excel time-of-day serial (fraction of day). Ignore whole-day part if present.
      const fraction = value % 1;
      const totalSeconds = Math.round(fraction * 24 * 60 * 60);
      const h = Math.floor(totalSeconds / 3600) % 24;
      const m = Math.floor((totalSeconds % 3600) / 60);
      const s = totalSeconds % 60;
      return { h, m, s };
    }

    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return {
        h: value.getHours(),
        m: value.getMinutes(),
        s: value.getSeconds(),
      };
    }

    const match = String(value)
      .trim()
      .match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
    if (!match) return null;
    const h = Number(match[1]);
    const m = Number(match[2]);
    const s = match[3] != null ? Number(match[3]) : 0;
    if (h > 23 || m > 59) return null;
    return { h, m, s };
  }

  private combineNominaDateTime(
    base: Date,
    time: { h: number; m: number; s: number },
  ): Date {
    return new Date(
      base.getFullYear(),
      base.getMonth(),
      base.getDate(),
      time.h,
      time.m,
      time.s || 0,
    );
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
    const checadorPreview: ChecadorPreviewRow[] = [];

    rawRows.forEach((raw, index) => {
      const mapped = this.mapRowHeaders(raw);
      const rowNumber = firstDataExcelRow + index;
      const employeeId = this.asText(mapped['id']);
      const nombre = this.asText(mapped['nombre']);
      const apellido = this.asText(mapped['apellido']);
      const employeeName = [nombre, apellido].filter(Boolean).join(' ').trim() || '(sin nombre)';
      const departamento = this.displayCell(mapped['departamento']);
      const fechaDisplay = this.displayCell(mapped['fecha']);
      const horario = this.displayCell(mapped['horario']);
      const horaInicioDisplay = this.displayCell(mapped['horaInicio']);
      const horaFinalDisplay = this.displayCell(mapped['horaFinal']);
      const entradaDisplay = this.displayCell(mapped['entrada']);
      const salidaDisplayRaw = this.displayCell(mapped['salida']);
      const horasTrabajadas = this.displayCell(mapped['horasTrabajadas']);
      const fechaFallback = mapped['fecha'];

      const basePreview = {
        rowNumber,
        nombre,
        apellido,
        id: employeeId,
        departamento,
        fecha: fechaDisplay,
        horario,
        horaInicio: horaInicioDisplay,
        horaFinal: horaFinalDisplay,
        horasTrabajadas,
      };

      if (!employeeId) {
        issues.push({
          rowNumber,
          employeeId: '',
          employeeName,
          message: 'Falta ID del empleado; se omitió la fila completa.',
        });
        checadorPreview.push({
          ...basePreview,
          status: 'omitted',
          tooltip: 'Falta ID del empleado; no se exporta.',
          id: '',
          entrada: entradaDisplay || '—',
          salida: salidaDisplayRaw || '—',
          entradaFilled: false,
          salidaFilled: false,
        });
        return;
      }

      const entradaPunch = this.normalizeToErpFecha(mapped['entrada'], fechaFallback);
      const salidaPunch = this.normalizeToErpFecha(mapped['salida'], fechaFallback);

      // Solo omitir cuando no hay ninguna de las dos checadas.
      if (!entradaPunch && !salidaPunch) {
        const tip = 'Sin registro de entrada ni de salida; no se exporta.';
        issues.push({ rowNumber, employeeId, employeeName, message: tip });
        checadorPreview.push({
          ...basePreview,
          status: 'omitted',
          tooltip: tip,
          entrada: entradaDisplay || '—',
          salida: salidaDisplayRaw || '—',
          entradaFilled: false,
          salidaFilled: false,
        });
        return;
      }

      // Verde: ambas checadas reales.
      // Ajuste madrugada→11:59PM (solo día mayor) lo hace applyOvernightSalidaCap.
      if (entradaPunch && salidaPunch) {
        rows.push(this.buildErpRow(employeeId, entradaPunch, 'ENTRADA'));
        rows.push(this.buildErpRow(employeeId, salidaPunch, 'SALIDA'));
        checadorPreview.push({
          ...basePreview,
          status: 'complete',
          tooltip: null,
          entrada: entradaDisplay || entradaPunch,
          salida: salidaDisplayRaw || salidaPunch,
          entradaFilled: false,
          salidaFilled: false,
        });
        return;
      }

      // Amarillo: hay entrada, falta salida → rellenar con Hora final del trabajo.
      if (entradaPunch && !salidaPunch) {
        const salidaFilled = this.normalizeToErpFecha(mapped['horaFinal'], fechaFallback);
        if (salidaFilled) {
          rows.push(this.buildErpRow(employeeId, entradaPunch, 'ENTRADA'));
          rows.push(this.buildErpRow(employeeId, salidaFilled, 'SALIDA'));
          const tip =
            'Sin último registro de salida: se usó Hora final del trabajo para SALIDA.';
          issues.push({ rowNumber, employeeId, employeeName, message: tip });
          checadorPreview.push({
            ...basePreview,
            status: 'filled_salida',
            tooltip: tip,
            entrada: entradaDisplay || entradaPunch,
            salida: salidaFilled,
            entradaFilled: false,
            salidaFilled: true,
          });
          return;
        }

        const tip =
          'Tiene ENTRADA pero no SALIDA ni Hora final del trabajo; no se exporta.';
        issues.push({ rowNumber, employeeId, employeeName, message: tip });
        checadorPreview.push({
          ...basePreview,
          status: 'incomplete',
          tooltip: tip,
          entrada: entradaDisplay || entradaPunch,
          salida: '—',
          entradaFilled: false,
          salidaFilled: false,
        });
        return;
      }

      // Amarillo: hay salida, falta entrada → rellenar con Hora de inicio del trabajo.
      const entradaFilled = this.normalizeToErpFecha(mapped['horaInicio'], fechaFallback);
      if (salidaPunch && entradaFilled) {
        rows.push(this.buildErpRow(employeeId, entradaFilled, 'ENTRADA'));
        rows.push(this.buildErpRow(employeeId, salidaPunch, 'SALIDA'));
        const tip =
          'Sin primer registro de entrada: se usó Hora de inicio del trabajo para ENTRADA.';
        issues.push({ rowNumber, employeeId, employeeName, message: tip });
        checadorPreview.push({
          ...basePreview,
          status: 'filled_entrada',
          tooltip: tip,
          entrada: entradaFilled,
          salida: salidaDisplayRaw || salidaPunch,
          entradaFilled: true,
          salidaFilled: false,
        });
        return;
      }

      const tip =
        'Tiene SALIDA pero no ENTRADA ni Hora de inicio del trabajo; no se exporta.';
      issues.push({ rowNumber, employeeId, employeeName, message: tip });
      checadorPreview.push({
        ...basePreview,
        status: 'incomplete',
        tooltip: tip,
        entrada: '—',
        salida: salidaDisplayRaw || salidaPunch || '—',
        entradaFilled: false,
        salidaFilled: false,
      });
    });

    return {
      rows,
      issues,
      sourceRowCount: rawRows.length,
      checadorPreview,
    };
  }

  /** Valor legible para preview (sin inventar fechas). */
  private displayCell(value: unknown): string {
    if (value == null || value === '') return '';
    if (typeof value === 'string') {
      const t = value.trim();
      return this.isMissingToken(t) ? '' : t;
    }
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return this.formatErpFecha(value);
    }
    if (typeof value === 'number' && Number.isFinite(value)) {
      // Excel serial date/time
      const parsed = XLSX.SSF.parse_date_code(value);
      if (parsed) {
        const d = new Date(
          parsed.y,
          parsed.m - 1,
          parsed.d,
          parsed.H || 0,
          parsed.M || 0,
          Math.floor(parsed.S || 0),
        );
        // Time-only serials (0–1) show as time; full dates as ERP fecha.
        if (value > 0 && value < 1) {
          return this.formatErpFecha(d).split(' ').slice(1).join(' ');
        }
        return this.formatErpFecha(d);
      }
      return String(value);
    }
    return String(value).trim();
  }

  private buildErpRow(
    employeeId: string,
    fecha: string,
    tipo: 'ENTRADA' | 'SALIDA',
    opts?: { midnightAdjusted?: boolean; rellenado?: boolean },
  ): ErpRow {
    return {
      CVE_EMPL: this.clip(employeeId, LEN.CVE_EMPL),
      FECHA: this.cleanText(fecha),
      LUGAR: this.clip(FIXED_LUGAR, LEN.LUGAR),
      CVE_SUC: this.clip(FIXED_SUC, LEN.CVE_SUC),
      TIPO: this.clip(tipo, LEN.TIPO) as 'ENTRADA' | 'SALIDA',
      midnightAdjusted: opts?.midnightAdjusted || undefined,
      rellenado: opts?.rellenado || undefined,
    };
  }

  /**
   * Proximidad de entrada (Checador viejo):
   * - cerca de 8–9:00 → salida = 16:00 mismo día
   * - cerca de 16:00 → salida = 23:30 mismo día
   * - cerca de 20:00 → salida = 03:00 día siguiente
   */
  private fillNominaSalidaFromEntrada(
    dayDate: Date,
    ent: { h: number; m: number; s: number },
  ): {
    sal: { h: number; m: number; s: number };
    pattern: NominaShiftPattern;
  } {
    const pattern = this.nearestNominaEntradaPattern(ent);
    if (pattern === 'cerca_9') {
      return { sal: { h: 16, m: 0, s: 0 }, pattern };
    }
    if (pattern === 'cerca_16') {
      return { sal: { h: 23, m: 30, s: 0 }, pattern };
    }
    return { sal: { h: 3, m: 0, s: 0 }, pattern };
  }

  /**
   * Regla inversa: hay Sal. y falta Ent. → inferir entrada según patrón de turno.
   */
  private fillNominaEntradaFromSalida(
    dayDate: Date,
    sal: { h: number; m: number; s: number },
  ): {
    ent: { h: number; m: number; s: number };
    pattern: NominaShiftPattern;
  } {
    const pattern = this.nearestNominaSalidaPattern(sal);
    if (pattern === 'cerca_9') {
      return { ent: { h: 9, m: 0, s: 0 }, pattern };
    }
    if (pattern === 'cerca_16') {
      return { ent: { h: 16, m: 0, s: 0 }, pattern };
    }
    return { ent: { h: 20, m: 0, s: 0 }, pattern };
  }

  private nearestNominaEntradaPattern(t: {
    h: number;
    m: number;
    s: number;
  }): NominaShiftPattern {
    const mins = t.h * 60 + t.m;
    const anchors: { pattern: NominaShiftPattern; mins: number }[] = [
      { pattern: 'cerca_9', mins: 9 * 60 },
      { pattern: 'cerca_16', mins: 16 * 60 },
      { pattern: 'cerca_20', mins: 20 * 60 },
    ];
    let best = anchors[0];
    let bestDist = Number.POSITIVE_INFINITY;
    for (const a of anchors) {
      const dist = Math.abs(mins - a.mins);
      if (dist < bestDist) {
        best = a;
        bestDist = dist;
      }
    }
    return best.pattern;
  }

  /**
   * Clasifica Sal. por proximidad a las salidas típicas de cada patrón:
   * 9→16:00, 16→23:30, 20→03:00.
   */
  private nearestNominaSalidaPattern(t: {
    h: number;
    m: number;
    s: number;
  }): NominaShiftPattern {
    const mins = t.h * 60 + t.m;
    const anchors: { pattern: NominaShiftPattern; mins: number }[] = [
      { pattern: 'cerca_9', mins: 16 * 60 },
      { pattern: 'cerca_16', mins: 23 * 60 + 30 },
      { pattern: 'cerca_20', mins: 3 * 60 },
    ];
    let best = anchors[0];
    let bestDist = Number.POSITIVE_INFINITY;
    for (const a of anchors) {
      const dist = this.circularMinuteDistance(mins, a.mins);
      if (dist < bestDist) {
        best = a;
        bestDist = dist;
      }
    }
    return best.pattern;
  }

  private circularMinuteDistance(a: number, b: number): number {
    const diff = Math.abs(a - b) % (24 * 60);
    return Math.min(diff, 24 * 60 - diff);
  }

  private describeNominaShiftPattern(pattern: NominaShiftPattern): string {
    if (pattern === 'cerca_9') return 'cerca de 8–9:00 → Sal. 16:00';
    if (pattern === 'cerca_16') return 'cerca de 16:00 → Sal. 23:30';
    return 'cerca de 20:00 → Sal. 03:00 día siguiente';
  }

  private toMinutesOfDay(parts: {
    hour: number;
    minute: number;
    second: number;
  }): number {
    return parts.hour * 3600 + parts.minute * 60 + parts.second;
  }

  /**
   * Tiempo extra solo si la salida es después de las 3:00 AM (día mayor).
   * Ej. Sal. 5:15 AM → "2h 15m"; Sal. 2:00 AM → null (no cuenta).
   */
  private formatTiempoExtra(salidaErp: string): string | null {
    const parts = this.parseErpFechaToParts(salidaErp);
    if (!parts) return null;
    const totalMins = parts.hour * 60 + parts.minute;
    const from3am = 3 * 60;
    if (totalMins <= from3am) return null;
    const extra = totalMins - from3am;
    const h = Math.floor(extra / 60);
    const m = extra % 60;
    return `${h}h ${String(m).padStart(2, '0')}m`;
  }

  private patchPreviewMidnight<
    T extends {
      salida: string;
      tooltip: string | null;
      midnightAdjusted?: boolean;
      salidaErp?: string;
      tiempoExtra?: string;
      nightShiftRolled?: boolean;
    },
  >(
    preview: T,
    adj: { empId: string; oldFecha: string; newFecha: string },
    tip: string,
    markNightShift = false,
  ): T {
    const realSalida = adj.oldFecha;
    return {
      ...preview,
      // Preview: se muestra la salida real; ERP sigue en 11:59 PM.
      salida: realSalida,
      salidaErp: adj.newFecha,
      tiempoExtra: this.formatTiempoExtra(realSalida) ?? undefined,
      midnightAdjusted: true,
      nightShiftRolled: markNightShift ? true : preview.nightShiftRolled,
      tooltip: preview.tooltip ? `${preview.tooltip} · ${tip}` : tip,
    };
  }

  /**
   * Solo en el día mayor del archivo: si la SALIDA cae en madrugada
   * (cruzó medianoche respecto a la ENTRADA, ej. 7PM → 2AM), en ERP se pone
   * 11:59:00 PM del día de la entrada. Turnos nocturnos de otros días se dejan igual.
   */
  applyOvernightSalidaCap(result: ConversionResult): ConversionResult {
    const dayKeys = result.rows
      .map((row) => this.parseErpFechaToParts(row.FECHA)?.dayKey)
      .filter((k): k is string => !!k);
    if (!dayKeys.length) return result;

    const maxDayKey = dayKeys.reduce((max, key) => (key > max ? key : max));
    const tip =
      'Salida en madrugada del día mayor → 11:59:00 PM del día de entrada.';
    const adjustments: { empId: string; oldFecha: string; newFecha: string }[] = [];
    const rows = [...result.rows];

    for (let i = 0; i < rows.length - 1; i++) {
      const entrada = rows[i];
      const salida = rows[i + 1];
      if (entrada.TIPO !== 'ENTRADA' || salida.TIPO !== 'SALIDA') continue;
      if (entrada.CVE_EMPL !== salida.CVE_EMPL) continue;
      if (salida.midnightAdjusted) continue;

      const ep = this.parseErpFechaToParts(entrada.FECHA);
      const sp = this.parseErpFechaToParts(salida.FECHA);
      if (!ep || !sp) continue;

      // Solo si la salida cae en el día mayor del periodo.
      if (sp.dayKey !== maxDayKey) continue;

      const crossesMidnight =
        sp.dayKey > ep.dayKey ||
        (sp.dayKey === ep.dayKey && this.toMinutesOfDay(sp) < this.toMinutesOfDay(ep));
      if (!crossesMidnight) continue;

      const capped = new Date(ep.year, ep.month - 1, ep.day, 23, 59, 0);
      const newFecha = this.formatErpFecha(capped);
      adjustments.push({
        empId: salida.CVE_EMPL,
        oldFecha: salida.FECHA,
        newFecha,
      });
      rows[i + 1] = {
        ...salida,
        FECHA: newFecha,
        midnightAdjusted: true,
      };
    }

    if (!adjustments.length) return result;

    const findAdj = (id: string, salida: string) => {
      const exact = adjustments.find((a) => a.empId === id && a.oldFecha === salida);
      if (exact) return exact;
      const hit = adjustments.find((a) => a.empId === id);
      if (!hit) return null;
      const previewParts = this.parseErpFechaToParts(salida);
      const oldParts = this.parseErpFechaToParts(hit.oldFecha);
      if (
        previewParts &&
        oldParts &&
        previewParts.dayKey === oldParts.dayKey &&
        previewParts.hour === oldParts.hour &&
        previewParts.minute === oldParts.minute
      ) {
        return hit;
      }
      return null;
    };

    const checadorPreview = result.checadorPreview?.map((preview) => {
      const hit = findAdj(preview.id, preview.salida);
      if (!hit) return preview;
      return this.patchPreviewMidnight(preview, hit, tip);
    });

    const nominaPreview = result.nominaPreview?.map((preview) => {
      if (preview.midnightAdjusted) return preview;
      const hit = findAdj(preview.id, preview.salida);
      if (!hit) return preview;
      return this.patchPreviewMidnight(preview, hit, tip, true);
    });

    const issues = [...result.issues];
    for (const adj of adjustments) {
      issues.push({
        rowNumber: 0,
        employeeId: adj.empId,
        employeeName: adj.empId,
        message: `SALIDA en madrugada (día mayor) ${adj.oldFecha} → ${adj.newFecha}.`,
      });
    }

    return {
      ...result,
      rows,
      checadorPreview,
      nominaPreview,
      issues,
    };
  }

  /**
   * Si en el día mayor (fecha calendario más reciente del export) hay SALIDA
   * a las 12:00 AM, se mueve a 11:59:00 PM del día anterior.
   */
  applyMidnightSalidaAdjustment(result: ConversionResult): ConversionResult {
    const dayKeys = result.rows
      .map((row) => this.parseErpFechaToParts(row.FECHA)?.dayKey)
      .filter((k): k is string => !!k);

    if (!dayKeys.length) return result;

    const maxDayKey = dayKeys.reduce((max, key) => (key > max ? key : max));
    const tipMidnight =
      'SALIDA 12:00 AM del día mayor → 11:59:00 PM del día anterior.';

    const adjustments: { empId: string; oldFecha: string; newFecha: string }[] = [];

    const rows: ErpRow[] = result.rows.map((row) => {
      if (row.TIPO !== 'SALIDA') return row;
      const parts = this.parseErpFechaToParts(row.FECHA);
      if (!parts) return row;
      if (parts.dayKey !== maxDayKey) return row;
      // 12:00 AM = medianoche (inicio del día mayor)
      if (parts.hour !== 0 || parts.minute !== 0) return row;

      const oldFecha = row.FECHA;
      // 23:59 (24h) = 11:59:00 PM en formato ERP 12h AM/PM
      const adjusted = new Date(parts.year, parts.month - 1, parts.day - 1, 23, 59, 0);
      const newFecha = this.formatErpFecha(adjusted);
      adjustments.push({ empId: row.CVE_EMPL, oldFecha, newFecha });
      return {
        ...row,
        FECHA: newFecha,
        midnightAdjusted: true,
      };
    });

    const checadorPreview = result.checadorPreview?.map((preview) => {
      if (preview.midnightAdjusted) return preview;
      const hit = adjustments.find(
        (a) => a.empId === preview.id && a.oldFecha === preview.salida,
      );
      if (!hit) return preview;
      return this.patchPreviewMidnight(preview, hit, tipMidnight);
    });

    const nominaPreview = result.nominaPreview?.map((preview) => {
      if (preview.midnightAdjusted) return preview;
      const hit = adjustments.find(
        (a) => a.empId === preview.id && a.oldFecha === preview.salida,
      );
      if (!hit) return preview;
      return this.patchPreviewMidnight(preview, hit, tipMidnight, true);
    });

    const issues = [...result.issues];
    for (const row of rows) {
      if (!row.midnightAdjusted) continue;
      issues.push({
        rowNumber: 0,
        employeeId: row.CVE_EMPL,
        employeeName: row.CVE_EMPL,
        message: `SALIDA 12:00 AM del día mayor ajustada a ${row.FECHA}.`,
      });
    }

    return {
      ...result,
      rows,
      checadorPreview,
      nominaPreview,
      issues,
    };
  }

  private parseErpFechaToParts(fecha: string): {
    year: number;
    month: number;
    day: number;
    hour: number;
    minute: number;
    second: number;
    dayKey: string;
  } | null {
    const match = this.cleanText(fecha).match(
      /^(\d{2})\/(\d{2})\/(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})\s*(AM|PM)$/i,
    );
    if (!match) return null;
    const day = Number(match[1]);
    const month = Number(match[2]);
    const year = Number(match[3]);
    let hour = Number(match[4]);
    const minute = Number(match[5]);
    const second = Number(match[6]);
    const ampm = match[7].toUpperCase();
    if (ampm === 'PM' && hour < 12) hour += 12;
    if (ampm === 'AM' && hour === 12) hour = 0;
    const dayKey = `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    return { year, month, day, hour, minute, second, dayKey };
  }

  /** Trim + strip NBSP / odd whitespace so ERP never sees leading spaces. */
  private cleanText(value: unknown): string {
    return String(value ?? '')
      .replace(/\u00a0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  private clip(value: string, max: number): string {
    return this.cleanText(value).slice(0, max);
  }

  /**
   * ERP "Importación de accesos":
   * CVE_EMPL (C10), FECHA, LUGAR (C10), CVE_SUC (C3), TIPO (C10)
   *
   * FECHA must be TEXT `dd/mm/yyyy hh:mm:ss AM/PM` (not Excel date serial).
   * If written as number, the ERP shows values like 46351.356944 and rejects them.
   *
   * Formato Excel 5.0/95 (BIFF5 / .xls). Estilos (negrita/relleno) no se conservan
   * en este formato; el marcado naranja/negrita queda solo en el preview de la web.
   */
  buildErpWorkbook(rows: ErpRow[]) {
    const worksheet: XLSX.WorkSheet = {};
    const headers = [...ERP_HEADERS];

    headers.forEach((header, c) => {
      const addr = XLSX.utils.encode_cell({ r: 0, c });
      worksheet[addr] = {
        t: 's',
        v: header,
        z: '@',
      };
    });

    rows.forEach((row, index) => {
      const r = index + 1;
      const values = [
        this.clip(row.CVE_EMPL, LEN.CVE_EMPL),
        this.cleanText(row.FECHA),
        this.clip(row.LUGAR || FIXED_LUGAR, LEN.LUGAR),
        this.clip(row.CVE_SUC || FIXED_SUC, LEN.CVE_SUC),
        this.clip(row.TIPO, LEN.TIPO),
      ];

      values.forEach((value, c) => {
        worksheet[XLSX.utils.encode_cell({ r, c })] = {
          t: 's',
          v: value,
          z: '@',
        };
      });
    });

    worksheet['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: rows.length, c: headers.length - 1 },
    });
    worksheet['!cols'] = [
      { wch: 12 },
      { wch: 26 },
      { wch: 12 },
      { wch: 10 },
      { wch: 10 },
    ];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Hoja1');
    return workbook;
  }

  /**
   * Nombre: {fechaMenor}-{fechaMayor}-ASISTENCIA-PARA-ALPHAERP.xls
   * Fechas en DD-MM-YYYY (sin `/`, inválido en nombres de archivo).
   * Tarjeta: si se pasa la vista origen, min/max salen de la columna Fecha
   * (incluye filas sin horario / sin asistencia exportada).
   */
  buildErpExportFilename(
    rows: ErpRow[],
    originView?: TarjetaSheetView | null,
    tipo: 'ASISTENCIA' | 'INCIDENCIAS' | 'TIEMPO-EXTRA' | 'VACACIONES' = 'ASISTENCIA',
  ): string {
    const originStamps = originView ? this.tarjetaOrigenFechaStamps(originView) : [];
    const stamps = originStamps.length ? originStamps : this.erpFechaStamps(rows);

    const fmt = (ms: number) => {
      const d = new Date(ms);
      const dd = String(d.getDate()).padStart(2, '0');
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      const yyyy = d.getFullYear();
      return `${dd}-${mm}-${yyyy}`;
    };

    if (!stamps.length) {
      return `${fmt(Date.now())}-${tipo}-PARA-ALPHAERP.xls`;
    }

    const min = Math.min(...stamps);
    const max = Math.max(...stamps);
    if (fmt(min) === fmt(max)) {
      return `${fmt(min)}-${tipo}-PARA-ALPHAERP.xls`;
    }
    return `${fmt(min)}-${fmt(max)}-${tipo}-PARA-ALPHAERP.xls`;
  }

  /** Timestamps de la columna Fecha del Excel origen (día local). */
  private tarjetaOrigenFechaStamps(view: TarjetaSheetView): number[] {
    const fechaIdx = this.findTarjetaColumn(view.headers, 'fecha');
    if (fechaIdx < 0) return [];
    const stamps: number[] = [];
    for (const row of view.rows) {
      const parsed = this.parseFlexibleDate(row[fechaIdx]);
      if (!parsed || Number.isNaN(parsed.getTime())) continue;
      stamps.push(
        new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate()).getTime(),
      );
    }
    return stamps;
  }

  private erpFechaStamps(rows: ErpRow[]): number[] {
    const stamps: number[] = [];
    for (const row of rows) {
      const match = this.cleanText(row.FECHA).match(
        /^(\d{2})\/(\d{2})\/(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})\s*(AM|PM)$/i,
      );
      if (!match) continue;
      const day = Number(match[1]);
      const month = Number(match[2]);
      const year = Number(match[3]);
      let hour = Number(match[4]);
      const minute = Number(match[5]);
      const second = Number(match[6]);
      const ampm = match[7].toUpperCase();
      if (ampm === 'PM' && hour < 12) hour += 12;
      if (ampm === 'AM' && hour === 12) hour = 0;
      const ms = new Date(year, month - 1, day, hour, minute, second).getTime();
      if (!Number.isNaN(ms)) stamps.push(ms);
    }
    return stamps;
  }

  downloadErpExcel(rows: ErpRow[], filename = 'erp-asistencia.xls'): void {
    const workbook = this.buildErpWorkbook(rows);
    // Excel 5.0/95 (BIFF5). bookSST:true con biff5 genera .xls corrupto en SheetJS 0.18.x.
    XLSX.writeFile(workbook, filename, {
      bookType: 'biff5',
      bookSST: false,
    });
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

  /** Texto de celda para la vista de tarjeta; no reescribe el valor de origen. */
  private tarjetaCellText(value: unknown): string {
    if (value == null) return '';
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      const dd = String(value.getDate()).padStart(2, '0');
      const mm = String(value.getMonth() + 1).padStart(2, '0');
      const yyyy = value.getFullYear();
      const hh = String(value.getHours()).padStart(2, '0');
      const min = String(value.getMinutes()).padStart(2, '0');
      if (value.getHours() === 0 && value.getMinutes() === 0 && value.getSeconds() === 0) {
        return `${dd}/${mm}/${yyyy}`;
      }
      return `${dd}/${mm}/${yyyy} ${hh}:${min}`;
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
