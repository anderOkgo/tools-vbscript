# Tools-vbscript

Colección personal de utilidades en VBScript para Windows: renombrado masivo de
archivos, copia/escaneo diferencial por extensión, inventario de hardware por
WMI, y personalización de unidades (ícono + etiqueta de volumen). Todos los
scripts son de la época de aprendizaje con CMD/VBS, desde 2012 hasta la fecha.

## Requisitos

- Windows con Windows Script Host (viene instalado por defecto).
- Se corren con doble click (usa `wscript.exe`, con ventanas de dialogo), o
  desde una consola con `cscript nombre.vbs` (igual de interactivo, pero con
  salida en la misma consola en vez de ventanas separadas).

## Scripts

Cada script tiene, al principio del archivo, un encabezado con el detalle
completo: qué pide, en qué orden, y qué efectos tiene en disco. Acá va solo un
índice de una línea por script — para el detalle, abrir el archivo.

| Script | Que hace |
|---|---|
| `CambiarCoincidenciaOprefijo.vbs` | Renombra en bloque los archivos de una carpeta y sus subcarpetas: agrega un prefijo, o busca y reemplaza texto en el nombre. |
| `CambiarIcono.vbs` | Prepara un `autorun.inf` con icono rotativo y etiqueta de volumen para la unidad actual (pensado para USB). |
| `ChangeExt.vbs` | Cambia la extension de los archivos que coincidan con una extension dada, recursivamente. |
| `CopyScanFiles.vbs` | Escanea o hace copia diferencial de archivos por extension, en una carpeta o en todo el sistema. |
| `CSFAviJpg.vbs` | Variante de `CopyScanFiles.vbs` sin preguntas: siempre copia `.mp4`/`.jpg` de todas las unidades. |
| `InventarioPC.vbs` | Junta datos de hardware/software del equipo por WMI, los muestra y los guarda en `Info<Equipo>.xls` (texto separado por tabs). |
| `RenamerList/CutNum.vbs` | Prepara `Lista.inf` a partir de `Lista2.inf`, recortando caracteres del principio de cada linea. |
| `RenamerList/RenamerDinamico.vbs` | Genera un `.bat` (`ExeRen.bat`) de rename en bloque a partir de `Lista.inf`, para archivos ya renombrados a un nombre base comun en el Explorador. |

`Iconos/` tiene los `.ico` y el `Contador.txt` (turno del icono rotativo) que usa `CambiarIcono.vbs`.

## Antes de usar cualquiera de estos

La mayoria hace operaciones **irreversibles** sobre archivos (renombrar, mover,
sobrescribir) y no piden confirmacion con vista previa. Probarlos primero
sobre una copia de los archivos, no sobre el original.

## Tests

Hay una suite de pruebas de regresion en `tests/` (no hay framework de tests
para VBScript, asi que se arma con `cscript` + PowerShell). Ver
[`tests/README.md`](tests/README.md) para como correrla y como funciona.

```powershell
powershell -File tests\run-tests.ps1
```
