import { Component, computed, inject, signal } from '@angular/core';
import {
  ChecadorPreviewRow,
  ConversionResult,
  ErpRow,
  ExcelConverterService,
  NominaPreviewRow,
  TARJETA_INCIDENCIA_CATALOG,
  TarjetaFormatError,
  TarjetaIncidenciaCatalogEntry,
  TarjetaIncidenciaRow,
  TarjetaOrigenDisplayRow,
  TarjetaSheetView,
} from './excel-converter.service';

type ImportKind = 'checador' | 'nomina' | 'tarjeta';
type AppTab = ImportKind | 'claves';
type ChecadorFilter =
  | 'all'
  | 'ok'
  | 'filled'
  | 'partial'
  | 'missing'
  | 'madrugada'
  | 'horasExtras';
type NominaFilter =
  | 'all'
  | 'ok'
  | 'filled'
  | 'partial'
  | 'missing'
  | 'incidencia'
  | 'descanso'
  | 'permiso'
  | 'vacaciones'
  | 'incapacidad'
  | 'falta'
  | 'madrugada'
  | 'horasExtras';

@Component({
  selector: 'app-root',
  imports: [],
  templateUrl: './app.html',
  styleUrl: './app.css',
})
export class App {
  private readonly converter = inject(ExcelConverterService);

  protected readonly fileName = signal<string | null>(null);
  protected readonly loading = signal(false);
  protected readonly error = signal<string | null>(null);
  protected readonly result = signal<ConversionResult | null>(null);
  protected readonly tarjetaView = signal<TarjetaSheetView | null>(null);
  /** Asistencia + Incidencias juntos; origen aparte. Abiertos por defecto. */
  protected readonly tarjetaExportBlocksOpen = signal(true);
  protected readonly tarjetaOrigenOpen = signal(true);
  /** Filtros de la tabla de origen (solo vista; no afectan exports). */
  protected readonly tarjetaOrigenIdFilter = signal('');
  protected readonly tarjetaOrigenTurnoFilter = signal('');
  protected readonly tarjetaOrigenDeptoFilter = signal('');
  /**
   * Filtro origen por incidencias relacionadas (ID+fecha).
   * '' = todas; '__none__' = sin incidencia; '__empty__' = incidencia sin CVE_INC; else clave.
   */
  protected readonly tarjetaOrigenIncidenciaFilter = signal('');
  /** Filtros preview incidencias (solo vista; download usa el set completo). */
  protected readonly tarjetaIncidenciaEmplFilter = signal('');
  /** '' = todas; '__empty__' = sin CVE_INC; else clave. */
  protected readonly tarjetaIncidenciaClaveFilter = signal('');
  protected readonly activeImport = signal<AppTab>('checador');
  protected readonly nominaFilter = signal<NominaFilter>('all');
  protected readonly checadorFilter = signal<ChecadorFilter>('all');
  /** Misma fuente que el export de incidencias. */
  protected readonly incidenciaClaves: ReadonlyArray<TarjetaIncidenciaCatalogEntry> =
    TARJETA_INCIDENCIA_CATALOG;
  /** True when the active filter is Incidencias or one of its subtypes. */
  protected readonly nominaIncidenciaBreakdownOpen = computed(() => {
    const filter = this.nominaFilter();
    return (
      filter === 'incidencia' ||
      filter === 'descanso' ||
      filter === 'permiso' ||
      filter === 'vacaciones' ||
      filter === 'incapacidad' ||
      filter === 'falta'
    );
  });

  protected readonly rows = computed<ErpRow[]>(() => this.result()?.rows ?? []);
  /** Vista previa simple del Excel ERP (primeras filas). */
  protected readonly previewRows = computed(() => this.rows().slice(0, 120));
  protected readonly hasData = computed(() => this.rows().length > 0);
  /** Empleados distintos que sí van en el Excel ERP descargable. */
  protected readonly erpEmployeeCount = computed(
    () => new Set(this.rows().map((r) => r.CVE_EMPL).filter(Boolean)).size,
  );

  protected readonly checadorPreview = computed<ChecadorPreviewRow[]>(
    () => this.result()?.checadorPreview ?? [],
  );
  protected readonly hasChecadorPreview = computed(() => this.checadorPreview().length > 0);
  protected readonly checadorSummary = computed(() => {
    const rows = this.checadorPreview();
    const ok = rows.filter((r) => r.status === 'complete').length;
    const filled = rows.filter(
      (r) => r.status === 'filled_salida' || r.status === 'filled_entrada',
    ).length;
    const partial = rows.filter((r) => r.status === 'incomplete').length;
    const noSchedule = rows.filter((r) => r.status === 'omitted');
    const missing = noSchedule.length;
    const madrugada = rows.filter((r) => r.midnightAdjusted).length;
    const horasExtras = rows.filter((r) => !!r.tiempoExtra).length;
    const missingEmployees = new Set(
      noSchedule.map((r) => r.id?.trim()).filter(Boolean),
    ).size;
    const missingList = noSchedule.map((r) => ({
      id: r.id?.trim() || '(sin ID)',
      nombre: [r.nombre, r.apellido].filter(Boolean).join(' ').trim() || '(sin nombre)',
      when: r.fecha || '—',
    }));
    const missingTooltip = this.buildNoScheduleTooltip(missingList);
    const employees = new Set(rows.map((r) => r.id?.trim()).filter(Boolean)).size;
    return {
      employees,
      checadas: ok + filled,
      ok,
      filled,
      partial,
      missing,
      madrugada,
      horasExtras,
      missingEmployees,
      missingTooltip,
      missingList,
    };
  });

  protected readonly checadorFilteredRows = computed(() => {
    const filter = this.checadorFilter();
    const rows = this.checadorPreview();
    if (filter === 'ok') {
      return rows.filter((r) => r.status === 'complete' && !r.midnightAdjusted);
    }
    if (filter === 'filled') {
      return rows.filter(
        (r) => r.status === 'filled_salida' || r.status === 'filled_entrada',
      );
    }
    if (filter === 'partial') return rows.filter((r) => r.status === 'incomplete');
    if (filter === 'missing') return rows.filter((r) => r.status === 'omitted');
    if (filter === 'madrugada') return rows.filter((r) => !!r.midnightAdjusted);
    if (filter === 'horasExtras') return rows.filter((r) => !!r.tiempoExtra);
    return rows;
  });

  protected readonly checadorPreviewGroups = computed(() => {
    const rows = this.checadorFilteredRows();
    const order: string[] = [];
    const map = new Map<
      string,
      { id: string; nombre: string; departamento: string; days: ChecadorPreviewRow[] }
    >();

    for (const row of rows) {
      const id = row.id?.trim() || '(sin ID)';
      if (!map.has(id)) {
        order.push(id);
        map.set(id, {
          id,
          nombre:
            [row.nombre, row.apellido].filter(Boolean).join(' ').trim() || '(sin nombre)',
          departamento: row.departamento || '',
          days: [],
        });
      }
      map.get(id)!.days.push(row);
    }

    const groups = order.map((id) => {
      const g = map.get(id)!;
      const ok = g.days.filter((d) => d.status === 'complete').length;
      const filled = g.days.filter(
        (d) => d.status === 'filled_salida' || d.status === 'filled_entrada',
      ).length;
      const partial = g.days.filter((d) => d.status === 'incomplete').length;
      const missing = g.days.filter((d) => d.status === 'omitted').length;
      const madrugada = g.days.filter((d) => d.midnightAdjusted).length;
      const horasExtras = g.days.filter((d) => !!d.tiempoExtra).length;
      const hasProblem = partial > 0 || missing > 0 || madrugada > 0 || filled > 0;
      return { ...g, ok, filled, partial, missing, madrugada, horasExtras, hasProblem };
    });

    if (this.checadorFilter() === 'all') {
      groups.sort((a, b) => Number(b.hasProblem) - Number(a.hasProblem));
    }
    return groups.slice(0, 80);
  });

  protected setChecadorFilter(filter: ChecadorFilter): void {
    this.checadorFilter.set(filter);
  }

  protected checadorStatusLabel(row: ChecadorPreviewRow): string {
    if (row.midnightAdjusted) return 'Madrugada';
    if (row.status === 'complete') return 'Completa';
    if (row.status === 'filled_salida' || row.status === 'filled_entrada') return 'Rellenada';
    if (row.status === 'incomplete') return 'Solo 1';
    return 'Sin horario';
  }

  protected checadorStatusClass(row: ChecadorPreviewRow): string {
    if (row.midnightAdjusted) return 'bg-brand-blue text-white';
    if (row.status === 'complete') return 'bg-ok text-white';
    if (row.status === 'filled_salida' || row.status === 'filled_entrada') {
      return 'bg-warn text-white';
    }
    if (row.status === 'incomplete') return 'bg-warn text-white';
    return 'bg-danger text-white';
  }

  protected readonly nominaPreview = computed<NominaPreviewRow[]>(
    () => this.result()?.nominaPreview ?? [],
  );
  protected readonly hasNominaPreview = computed(() => this.nominaPreview().length > 0);
  protected readonly hasTarjetaView = computed(() => {
    const view = this.tarjetaView();
    return !!view && (view.headers.length > 0 || view.preamble.length > 0 || view.rows.length > 0);
  });
  protected readonly tarjetaIncidencias = computed<TarjetaIncidenciaRow[]>(() => {
    const view = this.tarjetaView();
    return view ? this.converter.convertTarjetaIncidencias(view) : [];
  });
  protected readonly hasTarjetaIncidencias = computed(() => this.tarjetaIncidencias().length > 0);

  protected readonly tarjetaIncidenciaHasFilters = computed(() => {
    return (
      !!this.tarjetaIncidenciaEmplFilter().trim() || !!this.tarjetaIncidenciaClaveFilter()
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
        if (!id.includes(emplQ)) return false;
      }
      if (claveQ === '__empty__') {
        if ((row.clave ?? '').trim()) return false;
      } else if (claveQ) {
        if ((row.clave ?? '').trim() !== claveQ) return false;
      }
      return true;
    });
  });

  protected clearTarjetaIncidenciaFilters(): void {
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
        if (!id.includes(idQ)) return false;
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

  protected clearTarjetaOrigenFilters(): void {
    this.tarjetaOrigenIdFilter.set('');
    this.tarjetaOrigenTurnoFilter.set('');
    this.tarjetaOrigenDeptoFilter.set('');
    this.tarjetaOrigenIncidenciaFilter.set('');
  }

  private tarjetaOrigenIncidenciaKey(id: string, fecha: string): string {
    return `${(id ?? '').trim().toLowerCase()}|${(fecha ?? '').trim()}`;
  }

  private resetTarjetaOrigenFilters(): void {
    this.clearTarjetaOrigenFilters();
    this.clearTarjetaIncidenciaFilters();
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
  protected readonly nominaSummary = computed(() => {
    const rows = this.nominaPreview();
    // Checada = par ENTRADA+SALIDA. Mismo ID otro día = otra checada.
    const ok = rows.filter((r) => r.status === 'complete').length;
    const filled = rows.filter(
      (r) => r.status === 'filled_salida' || r.status === 'filled_entrada',
    ).length;
    const partial = rows.filter((r) => r.status === 'incomplete').length;
    const noSchedule = rows.filter((r) => r.status === 'omitted');
    const withIncidencia = noSchedule.filter((r) => !!r.incidencia);
    const plainMissing = noSchedule.filter((r) => !r.incidencia);
    const madrugada = rows.filter((r) => r.midnightAdjusted).length;
    const horasExtras = rows.filter((r) => !!r.tiempoExtra).length;
    const byIncidencia = {
      descanso: withIncidencia.filter((r) => r.incidencia === 'descanso').length,
      permiso: withIncidencia.filter((r) => r.incidencia === 'permiso').length,
      vacaciones: withIncidencia.filter((r) => r.incidencia === 'vacaciones').length,
      incapacidad: withIncidencia.filter((r) => r.incidencia === 'incapacidad').length,
      falta: withIncidencia.filter((r) => r.incidencia === 'falta').length,
    };
    const missingList = plainMissing.map((r) => ({
      id: r.id?.trim() || '(sin ID)',
      nombre: r.nombre || '(sin nombre)',
      when: r.dia || '—',
    }));
    const missingTooltip = this.buildNoScheduleTooltip(missingList);
    const employees = new Set(rows.map((r) => r.id?.trim()).filter(Boolean)).size;
    return {
      employees,
      checadas: ok + filled,
      ok,
      filled,
      partial,
      /** Omitidos con motivo en col. A */
      incidencias: withIncidencia.length,
      byIncidencia,
      /** Omitidos sin motivo mapeado */
      missing: plainMissing.length,
      omittedTotal: noSchedule.length,
      madrugada,
      horasExtras,
      missingEmployees: new Set(plainMissing.map((r) => r.id?.trim()).filter(Boolean)).size,
      missingTooltip,
      missingList,
      total: rows.length,
    };
  });

  /** Filas del preview según filtro activo. */
  protected readonly nominaFilteredRows = computed(() => {
    const filter = this.nominaFilter();
    const rows = this.nominaPreview();
    if (filter === 'ok') {
      return rows.filter((r) => r.status === 'complete' && !r.midnightAdjusted);
    }
    if (filter === 'filled') {
      return rows.filter(
        (r) => r.status === 'filled_salida' || r.status === 'filled_entrada',
      );
    }
    if (filter === 'partial') return rows.filter((r) => r.status === 'incomplete');
    if (filter === 'incidencia') {
      return rows.filter((r) => r.status === 'omitted' && !!r.incidencia);
    }
    if (
      filter === 'descanso' ||
      filter === 'permiso' ||
      filter === 'vacaciones' ||
      filter === 'incapacidad' ||
      filter === 'falta'
    ) {
      return rows.filter((r) => r.status === 'omitted' && r.incidencia === filter);
    }
    if (filter === 'missing') {
      return rows.filter((r) => r.status === 'omitted' && !r.incidencia);
    }
    if (filter === 'madrugada') return rows.filter((r) => !!r.midnightAdjusted);
    if (filter === 'horasExtras') return rows.filter((r) => !!r.tiempoExtra);
    return rows;
  });

  /**
   * Preview agrupado por empleado (como el Excel viejo: persona → días).
   */
  protected readonly nominaPreviewGroups = computed(() => {
    const rows = this.nominaFilteredRows();
    const order: string[] = [];
    const map = new Map<
      string,
      {
        id: string;
        nombre: string;
        days: NominaPreviewRow[];
      }
    >();

    for (const row of rows) {
      const id = row.id?.trim() || '(sin ID)';
      if (!map.has(id)) {
        order.push(id);
        map.set(id, { id, nombre: row.nombre || '(sin nombre)', days: [] });
      }
      const group = map.get(id)!;
      if (!group.nombre || group.nombre === '(sin nombre)') {
        group.nombre = row.nombre || group.nombre;
      }
      group.days.push(row);
    }

    const groups = order.map((id) => {
      const g = map.get(id)!;
      const ok = g.days.filter((d) => d.status === 'complete').length;
      const filled = g.days.filter(
        (d) => d.status === 'filled_salida' || d.status === 'filled_entrada',
      ).length;
      const partial = g.days.filter((d) => d.status === 'incomplete').length;
      const incidencias = g.days.filter((d) => d.status === 'omitted' && !!d.incidencia).length;
      const missing = g.days.filter((d) => d.status === 'omitted' && !d.incidencia).length;
      const madrugada = g.days.filter((d) => d.midnightAdjusted).length;
      const hasProblem = filled > 0 || partial > 0 || missing > 0 || madrugada > 0;
      return { ...g, ok, filled, partial, incidencias, missing, madrugada, hasProblem };
    });

    // En "Todos": primero quien tiene detalle a revisar.
    if (this.nominaFilter() === 'all') {
      groups.sort((a, b) => Number(b.hasProblem) - Number(a.hasProblem));
    }

    return groups.slice(0, 80);
  });

  protected setNominaFilter(filter: NominaFilter): void {
    this.nominaFilter.set(filter);
  }

  protected nominaStatusLabel(row: NominaPreviewRow): string {
    if (row.midnightAdjusted) return 'Madrugada';
    if (row.status === 'complete') return 'Completa';
    if (row.status === 'filled_salida' || row.status === 'filled_entrada') {
      return 'Usuario rellenado';
    }
    if (row.status === 'incomplete') return 'Solo 1';
    if (row.incidenciaLabel) return row.incidenciaLabel;
    return 'Sin horario';
  }

  protected nominaStatusClass(row: NominaPreviewRow): string {
    if (row.midnightAdjusted) return 'bg-brand-blue text-white';
    if (row.status === 'complete') return 'bg-ok text-white';
    if (row.status === 'filled_salida' || row.status === 'filled_entrada') {
      return 'bg-warn text-white';
    }
    if (row.status === 'incomplete') return 'bg-warn text-white';
    if (row.incidencia) return 'bg-ink-soft text-white';
    return 'bg-danger text-white';
  }

  /** Muestra hora legible; si viene FECHA ERP completa, deja fecha + hora en 2 líneas vía \n en template. */
  protected shortTime(value: string): string {
    if (!value || value === '—') return '—';
    const match = value.match(
      /^(\d{2}\/\d{2}\/\d{4})\s+(\d{1,2}:\d{2}:\d{2}\s*(?:AM|PM))$/i,
    );
    if (match) return match[2].replace(/\s+/g, ' ');
    return value;
  }

  protected shortDate(value: string): string {
    if (!value || value === '—') return '';
    const match = value.match(/^(\d{2}\/\d{2}\/\d{4})/);
    return match ? match[1] : '';
  }

  /** Texto corto para title + lista expandible para buscar. */
  private buildNoScheduleTooltip(
    items: { id: string; nombre: string; when: string }[],
  ): string {
    if (!items.length) return 'Ningún registro sin horarios.';
    const uniqueIds = [...new Set(items.map((i) => i.id))];
    const preview = uniqueIds.slice(0, 25).join(', ');
    const more = uniqueIds.length > 25 ? ` … (+${uniqueIds.length - 25})` : '';
    return `${items.length} registros sin Ent./Sal. · ${uniqueIds.length} empleados: ${preview}${more}`;
  }

  protected nominaTooltip(row: NominaPreviewRow): string {
    if (row.midnightAdjusted) {
      const extra = row.tiempoExtra ? ` Tiempo extra: ${row.tiempoExtra}.` : '';
      const erp = row.salidaErp ? ` En ERP: ${row.salidaErp}.` : '';
      return `${row.tooltip ?? ''} Salida real: ${row.salida}.${erp}${extra}`.trim();
    }
    return row.tooltip ?? '';
  }

  protected readonly issues = computed(() => this.result()?.issues ?? []);
  protected readonly hasIssues = computed(() => this.issues().length > 0);

  protected selectTab(tab: AppTab): void {
    this.activeImport.set(tab);
    this.error.set(null);
  }

  protected onActiveImportInput(event: Event): void {
    const tab = this.activeImport();
    if (tab === 'claves') return;
    this.onFileInput(event, tab);
  }

  protected download(): void {
    const data = this.rows();
    if (!data.length) return;
    // .xls Excel 5.0/95 (BIFF5) — nombre: fechaMenor-fechaMayor-ASISTENCIA-PARA-ALPHAERP.xls
    this.converter.downloadErpExcel(data, this.converter.buildErpExportFilename(data));
  }

  protected downloadTarjetaIncidencias(): void {
    const data = this.tarjetaIncidencias();
    if (!data.length) return;
    this.converter.downloadTarjetaIncidencias(data);
  }

  private onFileInput(event: Event, kind: ImportKind): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (file) {
      void this.processFile(file, kind);
    }
    input.value = '';
  }

  private async processFile(file: File, kind: ImportKind): Promise<void> {
    const lower = file.name.toLowerCase();
    if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
      this.error.set('Archivo no válido.');
      return;
    }

    this.loading.set(true);
    this.error.set(null);
    this.activeImport.set(kind);
    this.nominaFilter.set('all');
    this.checadorFilter.set('all');

    try {
      if (kind === 'tarjeta') {
        try {
          const view = await this.converter.parseTarjetaFile(file);
          this.fileName.set(file.name);
          this.resetTarjetaOrigenFilters();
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
            // Conserva la vista válida anterior; no construye asistencia/incidencias.
            this.error.set(err instanceof Error ? err.message : String(err));
            return;
          }
          this.fileName.set(file.name);
          this.result.set(null);
          this.tarjetaView.set(null);
          this.error.set('No se pudo leer el archivo.');
        }
        return;
      }

      this.fileName.set(file.name);
      this.tarjetaView.set(null);
      const converted =
        kind === 'nomina'
          ? await this.converter.parseNominaFile(file)
          : await this.converter.parseFile(file);
      this.result.set(converted);
      if (
        !converted.rows.length &&
        !(converted.checadorPreview?.length) &&
        !(converted.nominaPreview?.length)
      ) {
        this.error.set('Sin filas para exportar.');
      } else if (!converted.rows.length) {
        this.error.set('Sin filas exportables (revisa faltas en rojo).');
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
