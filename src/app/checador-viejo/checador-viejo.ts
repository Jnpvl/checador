import { Component, computed, inject, signal } from '@angular/core';
import {
  ConversionResult,
  ErpRow,
  ExcelConverterService,
  NominaPreviewRow,
} from '../core/excel-converter.service';
import { buildNoScheduleTooltip, shortTime } from '../shared/preview-format';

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
  selector: 'app-checador-viejo',
  imports: [],
  templateUrl: './checador-viejo.html',
})
export class ChecadorViejoComponent {
  private readonly converter = inject(ExcelConverterService);

  readonly fileName = signal<string | null>(null);
  readonly loading = signal(false);
  readonly error = signal<string | null>(null);
  protected readonly result = signal<ConversionResult | null>(null);
  protected readonly nominaFilter = signal<NominaFilter>('all');

  protected readonly rows = computed<ErpRow[]>(() => this.result()?.rows ?? []);
  protected readonly previewRows = computed(() => this.rows().slice(0, 120));
  readonly hasData = computed(() => this.rows().length > 0);
  readonly erpRowCount = computed(() => this.rows().length);
  readonly erpEmployeeCount = computed(
    () => new Set(this.rows().map((r) => r.CVE_EMPL).filter(Boolean)).size,
  );

  protected readonly nominaPreview = computed<NominaPreviewRow[]>(
    () => this.result()?.nominaPreview ?? [],
  );
  protected readonly hasNominaPreview = computed(() => this.nominaPreview().length > 0);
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

  protected readonly nominaSummary = computed(() => {
    const rows = this.nominaPreview();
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
    const missingTooltip = buildNoScheduleTooltip(missingList);
    const employees = new Set(rows.map((r) => r.id?.trim()).filter(Boolean)).size;
    return {
      employees,
      checadas: ok + filled,
      ok,
      filled,
      partial,
      incidencias: withIncidencia.length,
      byIncidencia,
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

  protected shortTime(value: string): string {
    return shortTime(value);
  }

  protected nominaTooltip(row: NominaPreviewRow): string {
    if (row.midnightAdjusted) {
      const extra = row.tiempoExtra ? ` Tiempo extra: ${row.tiempoExtra}.` : '';
      const erp = row.salidaErp ? ` En ERP: ${row.salidaErp}.` : '';
      return `${row.tooltip ?? ''} Salida real: ${row.salida}.${erp}${extra}`.trim();
    }
    return row.tooltip ?? '';
  }

  clearError(): void {
    this.error.set(null);
  }

  download(): void {
    const data = this.rows();
    if (!data.length) return;
    this.converter.downloadErpExcel(data, this.converter.buildErpExportFilename(data));
  }

  async importFile(file: File): Promise<void> {
    const lower = file.name.toLowerCase();
    if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
      this.error.set('Archivo no válido.');
      return;
    }

    this.loading.set(true);
    this.error.set(null);
    this.nominaFilter.set('all');

    try {
      this.fileName.set(file.name);
      const converted = await this.converter.parseNominaFile(file);
      this.result.set(converted);
      if (!converted.rows.length && !(converted.nominaPreview?.length)) {
        this.error.set('Sin filas para exportar.');
      } else if (!converted.rows.length) {
        this.error.set('Sin filas exportables (revisa faltas en rojo).');
      }
    } catch {
      this.result.set(null);
      this.error.set('No se pudo leer el archivo.');
    } finally {
      this.loading.set(false);
    }
  }
}
