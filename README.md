# Cuadre de Guías

Aplicación web construida con Next.js para conciliar archivos de **Sorteo** (`.xlsx`) contra los **desgloses por guía (AWB)** descargados de la plataforma (`.xls` o `.xlsx`). Todo el procesamiento se ejecuta en el navegador sin enviar archivos a servidores externos.

## Qué hace

- Lee el archivo de Sorteo tal como se exporta (sin mover columnas ni quitar duplicados manualmente) y agrupa automáticamente todas las guías (`AWB`) con sus conteos esperados.
- Permite cargar uno o varios desgloses (`.xls` crudos o `.xlsx`) a la vez, verificando que cada archivo corresponda a la guía correcta y ofreciendo reasignarlo en un clic si se soltó en otra fila.
- Cruza cada tracking contra el Sorteo validando `Destino`, `Estatus caja`, `CN35` y `AWB` con las mismas reglas de comparación de Excel, además de detectar trackings no encontrados (`#N/A`), faltantes en desglose y duplicados.
- Genera un resumen y listado de trackings con incidencias listo para copiar y reportar.
- Exporta el archivo `.xlsx` cuadrado por guía (con fórmulas de comparación, autofiltro y celdas con diferencia resaltadas) o todas las guías juntas en un `.zip`.

## Cómo levantarlo

### Requisitos

- Node.js 20 o superior
- `pnpm`

### Desarrollo local

```bash
pnpm install
pnpm dev
```

Abre `http://localhost:3000` en tu navegador.

### Producción

```bash
pnpm build
pnpm start
```

### Pruebas y validación

```bash
pnpm test
pnpm run typecheck
pnpm run lint
```
