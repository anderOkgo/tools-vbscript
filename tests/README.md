# Tests

VBScript no tiene un framework de unit tests. Esta carpeta implementa el enfoque
que mejor funciona para este tipo de scripts: **golden-master / characterization
testing** con `cscript` + PowerShell como corredor.

## Como correrlo

```powershell
powershell -File tests\run-tests.ps1
```

Termina con exit code `0` si todo pasa, `1` si algo falla. No modifica nada dentro
del repo: los fixtures se crean en una carpeta temporal (`$env:TEMP`) que se borra
al final.

## Estructura

```
tests/
  run-tests.ps1          corredor: arma fixtures, llama a cada test, resume resultados
  predicate_test.vbs      test autocontenido (no depende de ningun script real)
  mirrors/                 copias de logica de un script real que no se puede
                           probar llamando al script directamente (ver mas abajo
                           el motivo puntual de cada una)
    video_fallback_test.vbs
    wait_rename_test.vbs
```

## Que prueba cada test

| Test | Que valida | Como |
|---|---|---|
| Predicado de exclusion | `ChangeExt.vbs`, `CopyScanFiles.vbs` y `CSFAviJpg.vbs` no procesan archivos dentro de `C:\Windows` (y `CSFAviJpg.vbs` tampoco dentro de `Program Files`) | Tabla de rutas de prueba contra la logica real, con resultado esperado explicito |
| `ChangeExt.vbs` - filtra por extension | Solo se renombran los archivos cuya extension coincide con la pedida; el resto de la carpeta queda intacto | Fixture con `.jpg/.JPG/.txt/.md/.csv` mezclados, corriendo `ChangeExt.vbs` real (modo no interactivo, ver mas abajo) |
| `ChangeExt.vbs` - caso tipico | Cuando la carpeta ya tiene solo archivos con la extension pedida, el resultado no cambia | Fixture solo con `.jpg`, corriendo `ChangeExt.vbs` real |
| `InventarioPC.vbs` - fallback de video | Si la consulta WMI primaria no devuelve nada, se usa `Win32_VideoController` como respaldo | Fuerza el escenario "vacio" y verifica que el fallback complete el dato |
| `RenamerDinamico.vbs` - rename sincronico | El primer `WshShell.Run` espera a que el rename termine antes de seguir (ya no hay condicion de carrera) | Corre el `Run` real contra un archivo de prueba y confirma que el resultado existe antes de continuar |
| `CambiarIcono.vbs` - comando sin pipe | El comando generado encadena `label` y `attrib` con `&`, no con `\|` | Chequeo de texto sobre el archivo real |

## Por que "golden-master" y no unit tests clasicos

Estos scripts son interactivos (`InputBox`/`MsgBox`) y operan sobre el sistema de
archivos real (renombran, copian, borran). No hay forma limpia de mockear eso en
VBScript. La alternativa que usamos:

1. **Antes de tocar un script**, se extrae la version previa desde git
   (`git show HEAD:archivo.vbs`) — es la unica forma de tener un "antes" confiable,
   asi que conviene hacerlo *antes* de editar, no despues.
2. Se arma un fixture (carpeta de prueba aislada, con archivos de ejemplo
   representativos del caso real).
3. Se corre la version vieja contra una copia del fixture y la nueva contra otra
   copia identica.
4. Se compara el resultado contra lo **esperado explicitamente** (no solo
   viejo-vs-nuevo): un diff ciego solo te dice que algo cambio, no si el cambio es
   correcto. Ya nos paso una vez en este repo: la primera version de la tabla de
   expectativas del predicado de exclusion daba "FAIL" porque asumia que
   `ChangeExt.vbs` y `CopyScanFiles.vbs` debian excluir tambien `Program Files`,
   cuando en realidad esos dos scripts nunca protegieron esa carpeta (solo
   `CSFAviJpg.vbs` lo hace). El test detecto el error en mi supuesto, no en el
   codigo.

## Modo no interactivo: probar el script real en vez de un espejo

`ChangeExt.vbs`, `CopyScanFiles.vbs` y `CSFAviJpg.vbs` piden sus parametros con
`InputBox`, que abre un dialogo modal y no se puede automatizar de forma
confiable sin recurrir a `SendKeys` (justamente la tecnica fragil que se evito en
`RenamerDinamico.vbs`). La solucion, aplicada por ahora solo en `ChangeExt.vbs`:
agregarle un atajo no interactivo al script real.

```vbscript
If WScript.Arguments.Count >= 3 Then
    ext     = WScript.Arguments(0)
    new_ext = WScript.Arguments(1)
Else
    ext     = inputbox("Digite la extension ")
    new_ext = inputbox("Digite la nueva extension.")
End If
```

Es 100% compatible hacia atras (sin argumentos, se comporta exactamente igual
que antes) y permite que el test llame directamente a `ChangeExt.vbs`, sin
copia intermedia que mantener sincronizada. Por eso ya no existe
`ChangeExt_regression.vbs`.

`CopyScanFiles.vbs` y `CSFAviJpg.vbs` todavia no tienen este atajo — solo estan
cubiertos por el test del predicado de exclusion (que revisa la logica
booleana, no el copiado de archivos completo). Si se los toca seguido, vale la
pena aplicarles el mismo patron.

## Por que `video_fallback_test.vbs` y `wait_rename_test.vbs` siguen siendo espejos

Estos dos casos no se resuelven con el atajo de `WScript.Arguments`, por
razones distintas en cada uno:

- **`InventarioPC.vbs`**: `videoInfo()` no tiene ningun `InputBox` — el
  problema no es la interactividad, es que la consulta WMI primaria
  (`Win32_DisplayConfiguration`) devuelve datos en la mayoria de las maquinas
  (incluida la que se uso para probar esto), asi que no hay forma de disparar
  la rama del fallback (`Win32_VideoController`) corriendo el script real sin
  control sobre lo que devuelve WMI. `video_fallback_test.vbs` aisla esa rama
  y fuerza el escenario "la consulta primaria no devolvio nada".
- **`RenamerDinamico.vbs`**: aun agregandole un atajo para los 4 `InputBox`,
  el script real sigue directo hacia el bloque de Notepad + `SendKeys` (que no
  esta condicionado a como se obtuvieron los datos), y eso no es seguro para
  correr en automatico dentro de un test: abre una ventana real y manda teclas
  a ciegas. `wait_rename_test.vbs` prueba en aislamiento solo la linea que se
  corrigio (el `Run` con `wait=True`), sin llegar a esa parte.

**Costo de estos dos espejos**: si se modifica `videoInfo()` en
`InventarioPC.vbs` o la linea del `Run` en `RenamerDinamico.vbs`, hay que
actualizar el espejo correspondiente a mano, o el test queda validando codigo
viejo sin avisar.

## Agregar un test para un cambio nuevo

1. Extraer el "antes" con `git show HEAD:archivo.vbs > /tmp/antes.vbs` **antes**
   de editar (o desde el commit correspondiente si ya se edito).
2. Escribir un fixture minimo que dispare especificamente el caso que se esta
   arreglando (no hace falta cubrir todo el script, solo la parte que cambia).
3. Si el script es interactivo, evaluar primero si conviene agregarle un atajo
   de `WScript.Arguments` (como en `ChangeExt.vbs`) para probar el archivo
   real. Si el script tiene efectos posteriores que no son seguros de
   automatizar (ventanas, `SendKeys`, dependencias externas no controlables
   como WMI), aislar solo la parte relevante en un espejo dentro de
   `tests/mirrors/`.
4. Correr el fixture contra el "antes" y contra el "despues", y escribir el
   resultado esperado de forma explicita — no asumir que "distinto a lo viejo"
   ya significa "correcto".
5. Agregar el test a `run-tests.ps1` siguiendo el patron de los que ya estan.
