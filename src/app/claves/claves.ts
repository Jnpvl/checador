import { Component } from '@angular/core';
import {
  TARJETA_INCIDENCIA_CATALOG,
  TarjetaIncidenciaCatalogEntry,
} from '../core/excel-converter.service';

@Component({
  selector: 'app-claves',
  imports: [],
  templateUrl: './claves.html',
})
export class ClavesComponent {
  protected readonly incidenciaClaves: ReadonlyArray<TarjetaIncidenciaCatalogEntry> =
    TARJETA_INCIDENCIA_CATALOG;
}
