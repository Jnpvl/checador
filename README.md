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
3. Descarga el Excel ERP (`.xls` Excel 5.0/95).

En Checador High Link el preview marca:
- **Verde**: entrada + salida del checador → exporta ENTRADA + SALIDA.
- **Amarillo**: hay entrada pero falta salida → SALIDA = **Hora final del trabajo** → exporta ambas.
- **Rojo**: falta primer registro de entrada → no se exporta.

El Excel ERP solo incluye: CVE_EMPL, FECHA, LUGAR (`GENERAL`), CVE_SUC (`MAT`), TIPO.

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
