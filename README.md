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
3. Descarga el Excel ERP (`.xlsx`, con negrita en ajustes 12AM→11:59PM).

En Checador High Link el preview marca:
- **Verde**: entrada + salida del checador → exporta ambas.
- **Amarillo**: falta una checada → se rellena (entrada con **Hora de inicio** o salida con **Hora final**) → exporta ambas.
- **Rojo**: sin entrada ni salida → no se exporta.

En Checador viejo el preview marca:
- **Verde**: Ent. + Sal. del día → exporta ambas.
- **Amarillo**: falta Ent. o Sal. → se exporta solo lo que hay (este formato no trae hora programada para rellenar).
- **Rojo**: sin Ent. ni Sal. → no se exporta.
- Turno nocturno: si la salida cruza medianoche (ej. Ent. 7:00 PM → Sal. 2:00 AM), en el ERP **no** va la hora AM del día siguiente: se pone **11:59:00 PM** del día de la entrada (marcado en pantalla y en negrita en el Excel).

El Excel ERP solo incluye: CVE_EMPL, FECHA, LUGAR (`GENERAL`), CVE_SUC (`MAT`), TIPO.

También: si en el **día mayor** del periodo una SALIDA cae exactamente a las **12:00 AM**, se mueve a **11:59:00 PM** del día anterior. Aplica a High Link y Checador viejo.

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
