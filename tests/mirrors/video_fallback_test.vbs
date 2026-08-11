' Prueba aislada del fallback agregado a InventarioPC.vbs: cuando la consulta
' primaria (Win32_DisplayConfiguration, clase obsoleta) no devuelve filas, se debe
' usar Win32_VideoController como respaldo.
'
' Esta prueba fuerza VideoCompleta = "" para simular ese escenario sin depender de
' que la maquina donde se corre tenga o no soporte para la clase vieja.
' Si se modifica la funcion videoInfo() de InventarioPC.vbs, replicar el cambio aca.

Set WMI = GetObject("winmgmts:\\.\root\cimv2")
VideoCompleta = "" ' simula que el query primario no devolvio nada

if VideoCompleta = "" then
Set Videos = WMI.ExecQuery("Select * from Win32_VideoController",,48)
For Each Video in Videos
VideoTrageta = Video.Name
VideoResolucion = Video.CurrentHorizontalResolution & " x " & Video.CurrentVerticalResolution & " x " & Video.CurrentBitsPerPixel & " bits"
VideoCompleta= VideoTrageta & " " & VideoResolucion
Next
end if

If VideoCompleta <> "" Then
	WScript.Echo "PASS: fallback produjo -> " & VideoCompleta
Else
	WScript.Echo "FAIL: el fallback tambien quedo vacio (revisar si la maquina tiene Win32_VideoController)"
End If
