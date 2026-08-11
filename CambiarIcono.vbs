'============================================================
' PROPOSITO:
'   Prepara un autorun.inf oculto que asigna un icono (rotando
'   entre "limite" iconos de la carpeta Iconos\) y una etiqueta de
'   volumen fija a la unidad donde se ejecuta.
'
' USO:
'   Doble click, o: cscript CambiarIcono.vbs
'   (debe correrse desde la carpeta que tiene la subcarpeta Iconos\
'   con los .ico y Contador.txt)
'
' PIDE:
'   Nada por pantalla. La etiqueta ("label") y el limite de iconos
'   ("limite") estan fijos en las primeras 2 lineas del script.
'
' EFECTOS EN DISCO:
'   - Lee y actualiza Iconos\Contador.txt (rota 1..limite).
'   - Crea/sobreescribe Autorun.inf en la carpeta actual.
'   - Cambia la ETIQUETA DE VOLUMEN del disco actual (comando
'     "label") y oculta autorun.inf (attrib +h +s).
'============================================================

limite=6
label="AnderToshiba"
Set WshShell = WScript.CreateObject("Wscript.Shell")
Set obj_FSO = CreateObject("Scripting.FileSystemObject") 
Set Archivo = obj_FSO.OpenTextFile("Iconos\Contador.txt", 1)
num = Archivo.ReadLine
Archivo.Close 
Set ArchivoEscribir = obj_FSO.OpenTextFile("Iconos\Contador.txt", 2)
if CInt(num) < limite then
	ArchivoEscribir.WriteLine num+1
else
	ArchivoEscribir.WriteLine "1"
end if
ArchivoEscribir.Close
Set ArchivoAuto = obj_FSO.OpenTextFile("Autorun.inf", 2)
texto="[AutoRun]" & vbCrLf & "icon=Iconos\icono" & num & ".ico" & vbCrLf & "label=" & label
ArchivoAuto.WriteLine texto
comando="cmd /c label " & label & " & attrib +h +s  autorun.inf"
WshShell.Run comando,0