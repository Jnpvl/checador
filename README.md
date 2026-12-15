# checador

Aplicación Angular para convertir el Excel del checador al formato de asistencia que ocupa el ERP (Guaymas Protein).

## Requisitos

- Node.js 20+ (recomendado)
- npm

## Cómo correr

```bash
cd ~/Desktop/checador-guaymasprotein
npm install
ng serve
```

Abre [http://localhost:4200](http://localhost:4200).

También puedes usar `npm start`.

## Cómo usar

1. Elige el tipo de archivo:
   - **Checador High Link** — export del reloj High Link (Primero en entrar…).
   - **Checador viejo** — reporte semanal / formato legacy (filas por empleado/día).
2. Revisa la vista previa (opcional).
3. Descarga el Excel ERP (`.xls` Excel 5.0/95 para AlphaERP).

En Checador High Link el preview marca:
- **Verde**: entrada + salida del checador → exporta ambas.
- **Amarillo**: falta una checada → se rellena (entrada con **Hora de inicio** o salida con **Hora final**) → exporta ambas.
- **Rojo**: sin entrada ni salida → no se exporta.

En Checador viejo el preview marca:
- **Verde**: Ent. + Sal. del día → exporta ambas.
- **Amarillo (usuario rellenado)**: falta Ent. o Sal. y el día debería tener punch → se rellena por proximidad de turno y se exportan las dos:
  - cerca de **8–9:00** → salida = **16:00** mismo día
  - cerca de **16:00** → salida = **23:30** mismo día
  - cerca de **20:00** → salida = **03:00** día siguiente
  - Si hay Sal. y falta Ent., se aplica la regla al revés (16:00→09:00, 23:30→16:00, 03:00→20:00).
- **Rojo / incidencia**: sin Ent. ni Sal. (Descanso, Permiso, Vacaciones, etc. sin intención de trabajo) → no se inventa horario.
- Turno nocturno en el **día mayor**: si la salida cae en madrugada (ej. Ent. 7:00 PM → Sal. 2:00 AM del último día del periodo), en el ERP se pone **11:59:00 PM** del día de la entrada. En otros días la hora AM se deja igual.

El Excel ERP solo incluye: CVE_EMPL, FECHA, LUGAR (`GENERAL`), CVE_SUC (`MAT`), TIPO.

También: si en el **día mayor** una SALIDA cae exactamente a las **12:00 AM**, se mueve a **11:59:00 PM** del día anterior. Aplica a High Link y Checador viejo.

### Columnas del checador (entrada)

Nombre, Apellido, ID, Departamento, Fecha, Horario, Hora de inicio del trabajo, Hora final del trabajo, Primer registro de entrada, Último registro de salida, Horas trabajadas.

### Columnas del Excel ERP (salida)

| Columna  | Tipo ERP     | Valor                       |
|----------|--------------|-----------------------------|
| CVE_EMPL | Caracter 10  | ID del empleado             |
| FECHA    | Fecha        | `dd/mm/yyyy hh:mm:ss AM/PM` |
| LUGAR    | Caracter 10  | `GENERAL` (fijo)            |
| CVE_SUC  | Caracter 3   | `MAT` (fijo)                |
| TIPO     | Caracter 10  | `ENTRADA` o `SALIDA`        |

## Stack

- Angular (standalone)
- Tailwind CSS
- SheetJS (`xlsx`)
