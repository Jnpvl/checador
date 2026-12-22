import { Component, computed, signal, viewChild } from '@angular/core';
import { ChecadorViejoComponent } from './checador-viejo/checador-viejo';
import { ClavesComponent } from './claves/claves';
import { HighLinkComponent } from './high-link/high-link';
import { TarjetaComponent } from './tarjeta/tarjeta';

type AppTab = 'checador' | 'nomina' | 'tarjeta' | 'claves';

@Component({
  selector: 'app-root',
  imports: [HighLinkComponent, ChecadorViejoComponent, TarjetaComponent, ClavesComponent],
  templateUrl: './app.html',
  styleUrl: './app.css',
})
export class App {
  /** High Link y Checador viejo siguen en el código; las pestañas no se muestran. */
  protected readonly showLegacyChecadorTabs = false;
  protected readonly activeImport = signal<AppTab>('tarjeta');

  private readonly highLink = viewChild(HighLinkComponent);
  private readonly checadorViejo = viewChild(ChecadorViejoComponent);
  private readonly tarjeta = viewChild(TarjetaComponent);

  protected readonly fileName = computed(() => this.activeFlow()?.fileName() ?? null);
  protected readonly loading = computed(() => this.activeFlow()?.loading() ?? false);
  protected readonly error = computed(() => this.activeFlow()?.error() ?? null);
  protected readonly hasData = computed(() => this.activeImportFlow()?.hasData() ?? false);
  protected readonly erpEmployeeCount = computed(
    () => this.activeImportFlow()?.erpEmployeeCount() ?? 0,
  );
  protected readonly erpRowCount = computed(() => this.activeImportFlow()?.erpRowCount() ?? 0);

  protected selectTab(tab: AppTab): void {
    const next =
      !this.showLegacyChecadorTabs && (tab === 'checador' || tab === 'nomina') ? 'tarjeta' : tab;
    this.activeImport.set(next);
    this.highLink()?.clearError();
    this.checadorViejo()?.clearError();
    this.tarjeta()?.clearError();
  }

  protected onActiveImportInput(event: Event): void {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = '';
    if (!file) return;

    const tab = this.activeImport();
    if (tab === 'checador') void this.highLink()?.importFile(file);
    else if (tab === 'nomina') void this.checadorViejo()?.importFile(file);
    else if (tab === 'tarjeta') void this.tarjeta()?.importFile(file);
  }

  protected download(): void {
    this.activeImportFlow()?.download();
  }

  private activeFlow(): HighLinkComponent | ChecadorViejoComponent | TarjetaComponent | undefined {
    const tab = this.activeImport();
    if (tab === 'checador') return this.highLink();
    if (tab === 'nomina') return this.checadorViejo();
    if (tab === 'tarjeta') return this.tarjeta();
    return undefined;
  }

  private activeImportFlow(): HighLinkComponent | ChecadorViejoComponent | undefined {
    const tab = this.activeImport();
    if (tab === 'checador') return this.highLink();
    if (tab === 'nomina') return this.checadorViejo();
    return undefined;
  }
}
