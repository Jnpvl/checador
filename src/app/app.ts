import { Component, computed, inject, signal } from '@angular/core';
import {
  ChecadorPreviewRow,
  ConversionResult,
  ErpRow,
  ExcelConverterService,
  NominaPreviewRow,
} from './excel-converter.service';

type ImportKind = 'checador' | 'nomina';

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
  protected readonly activeImport = signal<ImportKind>('checador');

  protected readonly rows = computed<ErpRow[]>(() => this.result()?.rows ?? []);
  /** Ajustadas 12AM→11:59PM primero (fáciles de ver), luego el resto hasta ~100. */
  protected readonly previewRows = computed(() => {
    const all = this.rows();
    const adjusted = all.filter((r) => r.midnightAdjusted);
    const rest = all.filter((r) => !r.midnightAdjusted).slice(0, 100);
    return [...adjusted, ...rest];
  });
  protected readonly hasData = computed(() => this.rows().length > 0);
  protected readonly midnightAdjustedRows = computed(() =>
    this.rows().filter((r) => r.midnightAdjusted),
  );
  protected readonly midnightAdjustedCount = computed(() => this.midnightAdjustedRows().length);

  protected midnightTooltip(row: ErpRow): string {
    if (!row.midnightAdjusted) return '';
    return `Salida en madrugada del día mayor → ${row.FECHA} (11:59:00 PM del día de entrada). Empleado ${row.CVE_EMPL}.`;
  }

  protected readonly checadorPreview = computed<ChecadorPreviewRow[]>(
    () => this.result()?.checadorPreview ?? [],
  );
  protected readonly hasChecadorPreview = computed(() => this.checadorPreview().length > 0);
  protected readonly checadorPreviewRows = computed(() => this.checadorPreview().slice(0, 200));

  protected readonly nominaPreview = computed<NominaPreviewRow[]>(
    () => this.result()?.nominaPreview ?? [],
  );
  protected readonly hasNominaPreview = computed(() => this.nominaPreview().length > 0);
  protected readonly nominaPreviewRows = computed(() => {
    const all = this.nominaPreview();
    const adjusted = all.filter((r) => r.midnightAdjusted);
    const incomplete = all.filter((r) => r.status === 'incomplete' && !r.midnightAdjusted);
    const complete = all
      .filter((r) => r.status === 'complete' && !r.midnightAdjusted)
      .slice(0, 150);
    const omitted = all.filter((r) => r.status === 'omitted').slice(0, 50);
    return [...adjusted, ...incomplete, ...complete, ...omitted];
  });

  protected nominaTooltip(row: NominaPreviewRow): string {
    if (row.midnightAdjusted) {
      return `${row.tooltip ?? ''} SALIDA ajustada a ${row.salida}.`.trim();
    }
    return row.tooltip ?? '';
  }

  protected readonly issues = computed(() => this.result()?.issues ?? []);
  protected readonly hasIssues = computed(() => this.issues().length > 0);

  protected onChecadorInput(event: Event): void {
    this.onFileInput(event, 'checador');
  }

  protected onNominaInput(event: Event): void {
    this.onFileInput(event, 'nomina');
  }

  protected download(): void {
    const data = this.rows();
    if (!data.length) return;
    // .xlsx (negrita 12AM→11:59PM) — nombre: fechaMenor-fechaMayor-ASISTENCIA-PARA-ALPHAERP.xlsx
    this.converter.downloadErpExcel(data, this.converter.buildErpExportFilename(data));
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
    this.fileName.set(file.name);
    this.activeImport.set(kind);

    try {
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
      this.error.set('No se pudo leer el archivo.');
    } finally {
      this.loading.set(false);
    }
  }
}
