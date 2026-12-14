Mensaje = "Genera en PDF una lista de informes incorporada en el complemento, con las respuestas de defecto de cada informe" & vbNewLine

' Para cambiar las respuestas de defecto:
' Editar el informe con 'Inicio: Informes: Diseñar'
' Abrir el informe deseado con 'Archivo: Abrir'"
' Modificar las respuestas de defecto en 'Ver: Parámetros (preguntas)'" (la respuesta de defecto es la primera)
' Guarde el informe con el mismo o con otro nombre en un directorio con permiso de escritura

'Datos de los informes que se desea generar
RutaInformes = "C:\Users\Public\Presto\26.00\Reports\"
RutaDestino = "C:\Temp\"
Dim listaInformes(1) ' Incrementar como haga falta
listaInformes(0) = "01 Presupuestos y mediciones\Presupuesto y mediciones"
listaInformes(1) = "01 Presupuestos y mediciones\Hoja resumen del presupuesto"
' listaInformes(2) = ""
' listaInformes(3) = ""
' listaInformes(4) = ""

Set fso = CreateObject("Scripting.FileSystemObject")

' Caja de diálogo inicial
For i = 0 To UBound(listaInformes)
	If fso.FileExists(RutaInformes & listaInformes(i) & ".PrestoReport") = 0 Then
		Lista = Lista & "[NO EXISTE] "
	End If
	Lista = Lista & listaInformes(i) & vbNewLine
Next
respuesta = MsgBox(Mensaje & vbNewLine & RutaInformes & vbNewLine & vbNewLine & Lista & vbNewLine & "Destino: " & vbNewLine & RutaDestino & vbNewLine & vbNewLine, _
	vbOKCancel + vbQuestion, "Confirmación")
' Abandono
If respuesta = vbCancel Then WScript.Quit

Dim InformesImpresos
Imprime
MsgBox("Informes generados:" & vbNewLine & InformesImpresos)
' FINAL

Sub Imprime
	' Respuestas a la caja de diálogo de Imprimir
	Preguntar = 0 '0: Usa las respuestas por defecto, 1: Realiza las preguntas del informe al usuario
	Formato = 2 ' 0:ASCII, 1:RTF, 2:PDF  
	Lineas = 297 'Número de líneas por hoja. En PDF es la altura (mm)
	Columnas = 210 'Número de caracteres de cada línea. En PDF es la anchura (mm)
	Rango = 0 '0: Todo el documento, 1: Rango de páginas
	PagIni = 1
	PagFin = 5
	
	' Innecesarias en PDF
	Blancos = 1 '0: Rellena blancos, 1: No rellena
	Cabecera = 1 '0: No la imprime, 1: Primera página, 2: Siempre
	Separador = 1 '0: Ninguno, 1: Espacio, 2: Tabulador, 3: Coma, 4: Punto y coma
	Anadir = 0 '0: Añade, 1: Sobreescribe. En PDF siempre sobrescribe
	'En caso de "Añadir" comprueba si el archivo ya existe y pregunta si se quiere sobreescribir

	'Crea el objeto Presto
	Set po = GetObject("", "Presto.App.18")
	'Bloquea el interfaz de Presto durante el proceso  
	'po.SetModal(0)
	InformesImpresos = ""
	' Imprime
	For i = 0 To UBound(listaInformes)
		' Hasta el último "\"
		Ruta = Mid(listaInformes(i), 1, InStrRev(ListaInformes(i), "\"))
		' Desde el último "\"
		Informe = Mid(listaInformes(i), InStrRev(ListaInformes(i), "\") + 1)
		Origen = RutaInformes & Ruta & Informe & ".PrestoReport"
		Destino = RutaDestino & Informe & ".PDF"
		' Para comprobación
		' MsgBox Origen & vbNewLine & vbNewLine & Destino
		Error = po.ExportRPT(Origen, Destino, Preguntar, Formato, Blancos, Cabecera, Separador, Rango, PagIni, PagFin, Columnas, Lineas, Anadir)
		If Error = 0 Then
			InformesImpresos = InformesImpresos & listaInformes(i) & vbNewLine
		End If
	Next
	'Al terminar desbloquea de nuevo el interfaz de Presto
	'po.SetModal(1)
End Sub