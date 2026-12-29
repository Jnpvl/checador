import { Component, computed, DestroyRef, inject, signal } from '@angular/core';
import { TarjetaDashboardComponent } from './dashboard/dashboard';
import {
  ConversionResult,
  ErpRow,
  ExcelConverterService,
  TARJETA_INCIDENCIA_CATALOG,
  TarjetaFormatError,
  TarjetaIncidenciaCatalogEntry,
  TarjetaIncidenciaRow,
  TarjetaOrigenDisplayRow,
  TarjetaResumenRow,
  TarjetaVacacionesRow,
  TarjetaSheetView,
} from '../core/excel-converter.service';

@Component({
  selector: 'app-tarjeta',
  imports: [TarjetaDashboardComponent],
  templateUrl: './tarjeta.html',
})
export class TarjetaComponent {
  private readonly converter = inject(ExcelConverterService);
  private readonly destroyRef = inject(DestroyRef);
  private static readonly ID_FILTER_DELAY_MS = 300;
  private origenIdFilterTimer: ReturnType<typeof setTimeout> | null = null;
  private incidenciaEmplFilterTimer: ReturnType<typeof setTimeout> | null = null;
  private asistenciaEmplFilterTimer: ReturnType<typeof setTimeout> | null = null;

  constructor() {
    this.destroyRef.onDestroy(() => {
      this.cancelIdFilterTimer('origen');
      this.cancelIdFilterTimer('incidencia');
      this.cancelIdFilterTimer('asistencia');
    });
  }

  readonly fileName = signal<string | null>(null);
  readonly loading = signal(false);
  readonly error = signal<string | null>(null);
  protected readonly result = signal<ConversionResult | null>(null);
  protected readonly tarjetaView = signal<TarjetaSheetView | null>(null);
  /** Asistencia + Incidencias juntos; origen aparte. Abiertos por defecto. */
  protected readonly tarjetaExportBlocksOpen = signal(true);
  protected readonly tarjetaOrigenOpen = signal(true);
  /** Filtros de la tabla de origen (solo vista; no afectan exports). */
  /** Texto del input de ID (inmediato). */
  protected readonly tarjetaOrigenIdInput = signal('');
  /** ID aplicado al filtro (tras delay). Match exacto. */
  protected readonly tarjetaOrigenIdFilter = signal('');
  protected readonly tarjetaOrigenTurnoFilter = signal('');
  protected readonly tarjetaOrigenDeptoFilter = signal('');
  /**
   * Filtro origen por incidencias relacionadas (ID+fecha).
   * '' = todas; '__none__' = sin incidencia; '__empty__' = incidencia sin CVE_INC; else clave.
   */
  protected readonly tarjetaOrigenIncidenciaFilter = signal('');
  /** Filtros preview incidencias (solo vista; download usa el set completo). */
  /** Texto del input CVE_EMPL (inmediato). */
  protected readonly tarjetaIncidenciaEmplInput = signal('');
  /** CVE_EMPL aplicado al filtro (tras delay). Match exacto. */
  protected readonly tarjetaIncidenciaEmplFilter = signal('');
  /** '' = todas; '__empty__' = sin CVE_INC; else clave. */
  protected readonly tarjetaIncidenciaClaveFilter = signal('');
  /** Filtro preview asistencia ERP (solo vista; download usa el set completo). */
  protected readonly tarjetaAsistenciaEmplInput = signal('');
  /** CVE_EMPL aplicado al filtro de asistencia (tras delay). Match exacto. */
  protected readonly tarjetaAsistenciaEmplFilter = signal('');
  /** Misma fuente que el export de incidencias. */
  protected readonly incidenciaClaves: ReadonlyArray<TarjetaIncidenciaCatalogEntry> =
    TARJETA_INCIDENCIA_CATALOG;

  protected readonly rows = computed<ErpRow[]>(() => this.result()?.rows ?? []);
  /** Vista previa simple del Excel ERP (primeras filas). */
  protected readonly previewRows = computed(() => this.rows().slice(0, 120));
  readonly hasData = computed(() => this.rows().length > 0);
  /** Empleados distintos que sí van en el Excel ERP descargable. */
  protected readonly erpEmployeeCount = computed(
    () => new Set(this.rows().map((r) => r.CVE_EMPL).filter(Boolean)).size,
  );

  protected readonly tarjetaAsistenciaHasFilters = computed(
    () =>
      !!this.tarjetaAsistenciaEmplInput().trim() || !!this.tarjetaAsistenciaEmplFilter().trim(),
  );

  /** Filas de asistencia visibles (filtro CVE_EMPL solo vista). */
  protected readonly tarjetaAsistenciaFiltered = computed<ErpRow[]>(() => {
    const rows = this.rows();
    const emplQ = this.tarjetaAsistenciaEmplFilter().trim().toLowerCase();
    if (!emplQ) return rows;
    return rows.filter((row) => (row.CVE_EMPL ?? '').trim().toLowerCase() === emplQ);
  });

  /** CVE_EMPL distintos en las filas de asistencia visibles. */
  protected readonly tarjetaAsistenciaEmployeeCount = computed(
    () =>
      new Set(
        this.tarjetaAsistenciaFiltered()
          .map((r) => (r.CVE_EMPL ?? '').trim())
          .filter(Boolean),
      ).size,
  );

  protected onTarjetaAsistenciaEmplInput(value: string): void {
    this.tarjetaAsistenciaEmplInput.set(value);
    this.scheduleIdFilterApply('asistencia', value);
  }

  protected clearTarjetaAsistenciaFilters(): void {
    this.cancelIdFilterTimer('asistencia');
    this.tarjetaAsistenciaEmplInput.set('');
    this.tarjetaAsistenciaEmplFilter.set('');
  }

  protected readonly hasTarjetaView = computed(() => {
    const view = this.tarjetaView();
    return !!view && (view.headers.length > 0 || view.preamble.length > 0 || view.rows.length > 0);
  });
  private readonly tarjetaIncidenciasOrigen = computed<TarjetaIncidenciaRow[]>(() => {
    const view = this.tarjetaView();
    return view ? this.converter.convertTarjetaIncidencias(view) : [];
  });
  protected readonly tarjetaIncidencias = computed(() => this.tarjetaIncidenciasOrigen());
  protected readonly hasTarjetaIncidencias = computed(() => this.tarjetaIncidencias().length > 0);
  protected readonly tarjetaVacaciones = computed(() => {
    const view = this.tarjetaView();
    return view ? this.converter.convertTarjetaVacaciones(this.tarjetaIncidenciasOrigen(), view) : [];
  });
  protected readonly vacacionesEmpleadoFiltro = signal('');
  protected readonly vacacionesFiltradas = computed(() => {
    const filtro = this.vacacionesEmpleadoFiltro().trim().toLowerCase();
    return filtro ? this.tarjetaVacaciones().filter((row) => row.empleado.toLowerCase() === filtro) : this.tarjetaVacaciones();
  });
  protected descargarVacaciones(): void {
    const rows: TarjetaVacacionesRow[] = this.tarjetaVacaciones();
    if (!rows.length) return;
    const nombre = this.converter.buildErpExportFilename(this.rows(), this.tarjetaView(), 'VACACIONES');
    this.converter.downloadTarjetaVacaciones(rows, nombre);
  }

  protected readonly resumenFiltros = signal<Record<string, string>>({});
  protected readonly tarjetaApartados = computed(() => {
    const view = this.tarjetaView();
    return [
      { titulo: 'Tiempo extra', archivo: 'tarjeta-tiempo-extra.xls', rows: view ? this.converter.convertTarjetaTiempoExtra(view) : [] },
    ].map((apartado) => {
      const filtro = (this.resumenFiltros()[apartado.archivo] ?? '').trim().toLowerCase();
      return { ...apartado, visibles: filtro ? apartado.rows.filter((row) => row.id.toLowerCase() === filtro) : apartado.rows };
    });
  });

  protected filtrarResumen(archivo: string, value: string): void {
    this.resumenFiltros.update((filtros) => ({ ...filtros, [archivo]: value }));
  }

  protected descargarResumen(rows: TarjetaResumenRow[]): void {
    if (!rows.length) return;
    const nombre = this.converter.buildErpExportFilename(this.rows(), this.tarjetaView(), 'TIEMPO-EXTRA');
    this.converter.downloadTarjetaResumen(rows, nombre);
  }

  protected readonly tarjetaIncidenciaHasFilters = computed(() => {
    return (
      !!this.tarjetaIncidenciaEmplInput().trim() ||
      !!this.tarjetaIncidenciaEmplFilter().trim() ||
      !!this.tarjetaIncidenciaClaveFilter()
    );
  });

  /** Opciones CVE_INC presentes en el set (incl. sin clave). */
  protected readonly tarjetaIncidenciaClaveOptions = computed(() => {
    const rows = this.tarjetaIncidencias();
    const byClave = new Map<string, string>();
    let hasEmpty = false;
    for (const row of rows) {
      const clave = (row.clave ?? '').trim();
      if (!clave) {
        hasEmpty = true;
        continue;
      }
      if (!byClave.has(clave)) {
        byClave.set(clave, row.tipoPermiso?.trim() || clave);
      }
    }
    const options = [...byClave.entries()]
      .map(([value, nombre]) => ({
        value,
        label: nombre && nombre !== value ? `${value} · ${nombre}` : value,
      }))
      .sort((a, b) =>
        a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' }),
      );
    if (hasEmpty) {
      options.unshift({ value: '__empty__', label: 'Sin clave' });
    }
    return options;
  });

  protected readonly tarjetaIncidenciasFiltered = computed<TarjetaIncidenciaRow[]>(() => {
    const rows = this.tarjetaIncidencias();
    const emplQ = this.tarjetaIncidenciaEmplFilter().trim().toLowerCase();
    const claveQ = this.tarjetaIncidenciaClaveFilter();
    if (!emplQ && !claveQ) return rows;

    return rows.filter((row) => {
      if (emplQ) {
        const id = (row.id ?? '').trim().toLowerCase();
        if (id !== emplQ) return false;
      }
      if (claveQ === '__empty__') {
        if ((row.clave ?? '').trim()) return false;
      } else if (claveQ) {
        if ((row.clave ?? '').trim() !== claveQ) return false;
      }
      return true;
    });
  });

  /** CVE_EMPL distintos en las filas de incidencias visibles (respeta filtros). */
  protected readonly tarjetaIncidenciaEmployeeCount = computed(
    () =>
      new Set(
        this.tarjetaIncidenciasFiltered()
          .map((r) => (r.id ?? '').trim())
          .filter(Boolean),
      ).size,
  );

  protected onTarjetaIncidenciaEmplInput(value: string): void {
    this.tarjetaIncidenciaEmplInput.set(value);
    this.scheduleIdFilterApply('incidencia', value);
  }

  protected clearTarjetaIncidenciaFilters(): void {
    this.cancelIdFilterTimer('incidencia');
    this.tarjetaIncidenciaEmplInput.set('');
    this.tarjetaIncidenciaEmplFilter.set('');
    this.tarjetaIncidenciaClaveFilter.set('');
  }

  /** Nombre canónico del catálogo si hay clave; si no, texto de Tipo de permiso. */
  protected tarjetaIncidenciaNombre(row: TarjetaIncidenciaRow): string {
    const clave = (row.clave ?? '').trim();
    if (clave) {
      const hit = this.incidenciaClaves.find((item) => item.clave === clave);
      if (hit) return hit.nombre;
    }
    return (row.tipoPermiso ?? '').trim() || '—';
  }

  /** Origen con fichajes rellenados visibles (amarillo). */
  protected readonly tarjetaOrigenRows = computed<TarjetaOrigenDisplayRow[]>(() => {
    const view = this.tarjetaView();
    return view ? this.converter.buildTarjetaOrigenDisplay(view) : [];
  });

  /** Índices de columnas reales usadas por filtros de origen. */
  private readonly tarjetaOrigenCols = computed(() => {
    const headers = this.tarjetaView()?.headers ?? [];
    return {
      id: this.findTarjetaHeaderIndex(headers, 'id'),
      fecha: this.findTarjetaHeaderIndex(headers, 'fecha'),
      departamento: this.findTarjetaHeaderIndex(headers, 'departamento'),
      horario: this.findTarjetaHeaderIndex(headers, 'horario'),
      horaInicio: this.findTarjetaHeaderIndex(headers, 'hora de inicio del trabajo'),
      horaFinal: this.findTarjetaHeaderIndex(headers, 'hora final del trabajo'),
    };
  });

  protected readonly tarjetaOrigenColumnOrder = computed(() => {
    const headers = this.tarjetaView()?.headers ?? [];
    const order = headers.map((_, index) => index);
    const entrada = this.findTarjetaHeaderIndex(headers, 'hora de fichaje a la entrada');
    const salida = this.findTarjetaHeaderIndex(headers, 'hora de fichaje a la salida');
    if (entrada < 0 || salida < 0) return order;
    const withoutSalida = order.filter((index) => index !== salida);
    withoutSalida.splice(withoutSalida.indexOf(entrada) + 1, 0, salida);
    return withoutSalida;
  });

  /** Desde esta columna (inclusive) el origen se centra; -1 si no existe. */
  protected readonly tarjetaOrigenCenterFromCol = computed(
    () => this.tarjetaOrigenCols().horaInicio,
  );

  protected tarjetaOrigenCellCentered(colIndex: number): boolean {
    const from = this.tarjetaOrigenCenterFromCol();
    return from >= 0 && colIndex >= from;
  }

  protected readonly tarjetaOrigenHasFilters = computed(() => {
    return (
      !!this.tarjetaOrigenIdInput().trim() ||
      !!this.tarjetaOrigenIdFilter().trim() ||
      !!this.tarjetaOrigenTurnoFilter() ||
      !!this.tarjetaOrigenDeptoFilter() ||
      !!this.tarjetaOrigenIncidenciaFilter()
    );
  });

  /** Opciones únicas de turno: Horario, o inicio–final si no hay nombre de horario. */
  protected readonly tarjetaOrigenTurnoOptions = computed(() => {
    const view = this.tarjetaView();
    if (!view) return [] as { value: string; label: string }[];
    const cols = this.tarjetaOrigenCols();
    const byValue = new Map<string, string>();
    for (const row of view.rows) {
      const { value, label } = this.tarjetaTurnoFromCells(row, cols);
      if (!value) continue;
      if (!byValue.has(value)) byValue.set(value, label);
    }
    return [...byValue.entries()]
      .map(([value, label]) => ({ value, label }))
      .sort((a, b) => a.label.localeCompare(b.label, 'es'));
  });

  protected readonly tarjetaOrigenDeptoOptions = computed(() => {
    const view = this.tarjetaView();
    const deptoIdx = this.tarjetaOrigenCols().departamento;
    if (!view || deptoIdx < 0) return [] as string[];
    const values = new Set<string>();
    for (const row of view.rows) {
      const depto = (row[deptoIdx] ?? '').trim();
      if (depto) values.add(depto);
    }
    return [...values].sort((a, b) => a.localeCompare(b, 'es'));
  });

  /**
   * Opciones CVE_INC / tipo presentes en incidencias relacionadas al origen.
   * Incluye “Sin incidencia” y “Sin clave” cuando aplica.
   */
  protected readonly tarjetaOrigenIncidenciaOptions = computed(() => {
    const byClave = new Map<string, string>();
    let hasEmpty = false;
    for (const row of this.tarjetaIncidencias()) {
      const clave = (row.clave ?? '').trim();
      if (!clave) {
        hasEmpty = true;
        continue;
      }
      if (!byClave.has(clave)) {
        byClave.set(clave, row.tipoPermiso?.trim() || clave);
      }
    }
    const options: { value: string; label: string }[] = [
      { value: '__none__', label: 'Sin incidencia' },
    ];
    if (hasEmpty) {
      options.push({ value: '__empty__', label: 'Sin clave' });
    }
    options.push(
      ...[...byClave.entries()]
        .map(([value, nombre]) => ({
          value,
          label: nombre && nombre !== value ? `${value} · ${nombre}` : value,
        }))
        .sort((a, b) =>
          a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' }),
        ),
    );
    return options;
  });

  /** Claves de incidencia por ID+fecha de origen (vacío = sin incidencia). */
  private readonly tarjetaOrigenIncidenciaIndex = computed(() => {
    const index = new Map<string, Set<string>>();
    for (const row of this.tarjetaIncidencias()) {
      const key = this.tarjetaOrigenIncidenciaKey(row.id, row.fecha);
      let set = index.get(key);
      if (!set) {
        set = new Set<string>();
        index.set(key, set);
      }
      set.add((row.clave ?? '').trim());
    }
    return index;
  });

  protected readonly tarjetaOrigenFilteredRows = computed<TarjetaOrigenDisplayRow[]>(() => {
    const rows = this.tarjetaOrigenRows();
    const cols = this.tarjetaOrigenCols();
    const idQ = this.tarjetaOrigenIdFilter().trim().toLowerCase();
    const turnoQ = this.tarjetaOrigenTurnoFilter();
    const deptoQ = this.tarjetaOrigenDeptoFilter();
    const incidenciaQ = this.tarjetaOrigenIncidenciaFilter();
    if (!idQ && !turnoQ && !deptoQ && !incidenciaQ) return rows;

    const incidenciaIndex = incidenciaQ ? this.tarjetaOrigenIncidenciaIndex() : null;

    return rows.filter((row) => {
      if (idQ) {
        const id = (cols.id >= 0 ? row.cells[cols.id] : '')?.trim().toLowerCase() ?? '';
        if (id !== idQ) return false;
      }
      if (deptoQ) {
        const depto = (cols.departamento >= 0 ? row.cells[cols.departamento] : '')?.trim() ?? '';
        if (depto !== deptoQ) return false;
      }
      if (turnoQ) {
        const { value } = this.tarjetaTurnoFromCells(row.cells, cols);
        if (value !== turnoQ) return false;
      }
      if (incidenciaQ && incidenciaIndex) {
        const id = (cols.id >= 0 ? row.cells[cols.id] : '')?.trim() ?? '';
        const fecha = (cols.fecha >= 0 ? row.cells[cols.fecha] : '')?.trim() ?? '';
        const claves = incidenciaIndex.get(this.tarjetaOrigenIncidenciaKey(id, fecha));
        if (incidenciaQ === '__none__') {
          if (claves && claves.size > 0) return false;
        } else if (incidenciaQ === '__empty__') {
          if (!claves?.has('')) return false;
        } else if (!claves?.has(incidenciaQ)) {
          return false;
        }
      }
      return true;
    });
  });

  protected onTarjetaOrigenIdInput(value: string): void {
    this.tarjetaOrigenIdInput.set(value);
    this.scheduleIdFilterApply('origen', value);
  }

  protected clearTarjetaOrigenFilters(): void {
    this.cancelIdFilterTimer('origen');
    this.tarjetaOrigenIdInput.set('');
    this.tarjetaOrigenIdFilter.set('');
    this.tarjetaOrigenTurnoFilter.set('');
    this.tarjetaOrigenDeptoFilter.set('');
    this.tarjetaOrigenIncidenciaFilter.set('');
  }

  private scheduleIdFilterApply(
    which: 'origen' | 'incidencia' | 'asistencia',
    value: string,
  ): void {
    this.cancelIdFilterTimer(which);
    const timer = setTimeout(() => {
      if (which === 'origen') {
        this.tarjetaOrigenIdFilter.set(value);
        this.origenIdFilterTimer = null;
      } else if (which === 'incidencia') {
        this.tarjetaIncidenciaEmplFilter.set(value);
        this.incidenciaEmplFilterTimer = null;
      } else {
        this.tarjetaAsistenciaEmplFilter.set(value);
        this.asistenciaEmplFilterTimer = null;
      }
    }, TarjetaComponent.ID_FILTER_DELAY_MS);
    if (which === 'origen') this.origenIdFilterTimer = timer;
    else if (which === 'incidencia') this.incidenciaEmplFilterTimer = timer;
    else this.asistenciaEmplFilterTimer = timer;
  }

  private cancelIdFilterTimer(which: 'origen' | 'incidencia' | 'asistencia'): void {
    if (which === 'origen') {
      if (this.origenIdFilterTimer != null) {
        clearTimeout(this.origenIdFilterTimer);
        this.origenIdFilterTimer = null;
      }
      return;
    }
    if (which === 'incidencia') {
      if (this.incidenciaEmplFilterTimer != null) {
        clearTimeout(this.incidenciaEmplFilterTimer);
        this.incidenciaEmplFilterTimer = null;
      }
      return;
    }
    if (this.asistenciaEmplFilterTimer != null) {
      clearTimeout(this.asistenciaEmplFilterTimer);
      this.asistenciaEmplFilterTimer = null;
    }
  }

  private tarjetaOrigenIncidenciaKey(id: string, fecha: string): string {
    return `${(id ?? '').trim().toLowerCase()}|${(fecha ?? '').trim()}`;
  }

  private resetTarjetaOrigenFilters(): void {
    this.clearTarjetaOrigenFilters();
    this.clearTarjetaIncidenciaFilters();
    this.clearTarjetaAsistenciaFilters();
  }

  private findTarjetaHeaderIndex(headers: string[], expected: string): number {
    const want = this.normalizeTarjetaHeader(expected);
    return headers.findIndex((header) => this.normalizeTarjetaHeader(header) === want);
  }

  private normalizeTarjetaHeader(value: string): string {
    return value
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[._]/g, ' ')
      .replace(/[^a-z0-9\s]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  private tarjetaTurnoFromCells(
    cells: string[],
    cols: {
      horario: number;
      horaInicio: number;
      horaFinal: number;
    },
  ): { value: string; label: string } {
    const horario = (cols.horario >= 0 ? cells[cols.horario] : '')?.trim() ?? '';
    const inicio = (cols.horaInicio >= 0 ? cells[cols.horaInicio] : '')?.trim() ?? '';
    const final = (cols.horaFinal >= 0 ? cells[cols.horaFinal] : '')?.trim() ?? '';
    const window =
      inicio || final ? `${inicio || '—'}–${final || '—'}` : '';

    if (horario) {
      return {
        value: `h:${horario}`,
        label: window ? `${horario} · ${window}` : horario,
      };
    }
    if (window) {
      return { value: `t:${inicio}|${final}`, label: window };
    }
    return { value: '', label: '' };
  }

  protected tarjetaNota(row: {
    TIPO: string;
    rellenado?: boolean;
    midnightAdjusted?: boolean;
  }): string {
    const parts: string[] = [];
    if (row.rellenado) {
      parts.push(row.TIPO === 'ENTRADA' ? 'entrada rellenada' : 'salida rellenada');
    }
    if (row.midnightAdjusted) {
      parts.push('madrugada → 11:59 PM');
    }
    return parts.length ? parts.join(' · ') : '—';
  }

  clearError(): void {
    this.error.set(null);
  }

  download(): void {
    const data = this.rows();
    if (!data.length) return;
    const originView = this.tarjetaView();
    this.converter.downloadErpExcel(
      data,
      this.converter.buildErpExportFilename(data, originView),
    );
  }

  protected downloadTarjetaIncidencias(): void {
    const data = this.tarjetaIncidencias();
    if (!data.length) return;
    const nombre = this.converter.buildErpExportFilename(this.rows(), this.tarjetaView(), 'INCIDENCIAS');
    this.converter.downloadTarjetaIncidencias(data, nombre);
  }

  async importFile(file: File): Promise<void> {
    const lower = file.name.toLowerCase();
    if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
      this.error.set('Archivo no válido.');
      return;
    }

    this.loading.set(true);
    this.error.set(null);

    try {
      try {
        const view = await this.converter.parseTarjetaFile(file);
        this.fileName.set(file.name);
        this.resetTarjetaOrigenFilters();
        this.resumenFiltros.set({});
        this.vacacionesEmpleadoFiltro.set('');
        this.tarjetaView.set(view);
        this.result.set(this.converter.convertTarjetaAttendance(view));
        if (!view.headers.length && !view.rows.length && !view.preamble.length) {
          this.error.set('El archivo no tiene filas para mostrar.');
        }
      } catch (err) {
        const formatError =
          err instanceof TarjetaFormatError ||
          (err instanceof Error && err.name === 'TarjetaFormatError');
        if (formatError) {
          this.result.set(null);
          this.tarjetaView.set(null);
          this.fileName.set(null);
          this.error.set(err instanceof Error ? err.message : String(err));
          return;
        }
        this.fileName.set(file.name);
        this.result.set(null);
        this.tarjetaView.set(null);
        this.error.set('No se pudo leer el archivo.');
      }
    } catch {
      this.result.set(null);
      this.tarjetaView.set(null);
      this.error.set('No se pudo leer el archivo.');
    } finally {
      this.loading.set(false);
    }
  }
}
