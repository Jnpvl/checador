import { Component, computed, inject, signal } from '@angular/core';
import {
  ChecadorPreviewRow,
  ConversionResult,
  ErpRow,
  ExcelConverterService,
} from '../core/excel-converter.service';
import { buildNoScheduleTooltip, shortTime } from '../shared/preview-format';

type ChecadorFilter =
  | 'all'
  | 'ok'
  | 'filled'
  | 'partial'
  | 'missing'
  | 'madrugada'
  | 'horasExtras';

@Component({
  selector: 'app-high-link',
  imports: [],
  templateUrl: './high-link.html',
})
export class HighLinkComponent {
  private readonly converter = inject(ExcelConverterService);

  readonly fileName = signal<string | null>(null);
  readonly loading = signal(false);
  readonly error = signal<string | null>(null);
  protected readonly result = signal<ConversionResult | null>(null);
  protected readonly checadorFilter = signal<ChecadorFilter>('all');

  protected readonly rows = computed<ErpRow[]>(() => this.result()?.rows ?? []);
  protected readonly previewRows = computed(() => this.rows().slice(0, 120));
  readonly hasData = computed(() => this.rows().length > 0);
  readonly erpRowCount = computed(() => this.rows().length);
  readonly erpEmployeeCount = computed(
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
    const missingTooltip = buildNoScheduleTooltip(missingList);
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

  protected shortTime(value: string): string {
    return shortTime(value);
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
    this.checadorFilter.set('all');

    try {
      this.fileName.set(file.name);
      const converted = await this.converter.parseFile(file);
      this.result.set(converted);
      if (!converted.rows.length && !(converted.checadorPreview?.length)) {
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
