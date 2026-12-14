import { Component, computed, inject, signal } from '@angular/core';
import {
  ChecadorPreviewRow,
  ConversionResult,
  ErpRow,
  ExcelConverterService,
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
  /** Primeras 100 + todas las filas con ajuste 12AM→11:59PM (para que se vean en negrita). */
  protected readonly previewRows = computed(() => {
    const all = this.rows();
    const head = all.slice(0, 100);
    const adjusted = all.filter((r) => r.midnightAdjusted);
    const seen = new Set(head.map((r, i) => i));
    const extra = adjusted.filter((r) => {
      const idx = all.indexOf(r);
      return idx >= 100 && !seen.has(idx);
    });
    return [...head, ...extra];
  });
  protected readonly hasData = computed(() => this.rows().length > 0);
  protected readonly midnightAdjustedCount = computed(
    () => this.rows().filter((r) => r.midnightAdjusted).length,
  );

  protected readonly checadorPreview = computed<ChecadorPreviewRow[]>(
    () => this.result()?.checadorPreview ?? [],
  );
  protected readonly hasChecadorPreview = computed(() => this.checadorPreview().length > 0);
  protected readonly checadorPreviewRows = computed(() => this.checadorPreview().slice(0, 200));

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
