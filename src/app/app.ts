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
  protected readonly previewRows = computed(() => this.rows().slice(0, 100));
  protected readonly hasData = computed(() => this.rows().length > 0);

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
    const stamp = new Date().toISOString().slice(0, 10);
    // Excel 5.0/95 (BIFF5) para importación ERP
    this.converter.downloadErpExcel(data, `erp-asistencia-${stamp}.xls`);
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
