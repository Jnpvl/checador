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

El Excel ERP solo incluye: CVE_EMPL, FECHA, LUGAR (`GENERAL`), CVE_SUC (`MAT`), TIPO.

Si en el **día mayor** del periodo una SALIDA cae a las **12:00 AM**, se mueve a **11:59:00 PM** del día anterior (equivalente a 23:59 en 24h; en el Excel va en formato 12h AM/PM). Esas filas salen en **negrita** y con indicador en pantalla.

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
