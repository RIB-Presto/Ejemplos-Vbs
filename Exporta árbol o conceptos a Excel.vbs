'variable para la po de Presto
Dim po
'variables para la instancia y la hoja de Excel
Dim Excel, ExcelHoja 
'variables integer
Dim a, FilaExcel, x
'Const número de Campos
Const NumCampos = 9
'variable para guardar los datos de la po
Dim Comillas
Comillas = chr(34)

Dim Matriz
Redim Matriz(10000, NumCampos)
'variable para guardar los datos y escribirlos después solo en una celda, A1 o la que desee.
'de forma análoga
Dim Datos
ReDim Datos(10000, NumCampos)
'variables para nombre de tabla y comillas
Dim Tabla
Tabla="Relaciones"

'variable para los campos del árbol y de Conceptos que quiera exportar
'Campos para árbol
	Dim Campos
ReDim Campos(NumCampos + 1)
Campos(1) = "Nat"
Campos(2) = "CodSup"
Campos(3) = "CodInf"
Campos(4) = "Código2"
Campos(5) = "Resumen"
Campos(6) = "Ud"
Campos(7) = "CanPres"
Campos(8) = "Pres"

'Campos para conceptos
	Dim CamposConceptos
ReDim CamposConceptos(NumCampos + 1)
CamposConceptos(1) = "Nat"
CamposConceptos(2) = "Código"
CamposConceptos(3) = "Código2"
CamposConceptos(4) = "Resumen"
CamposConceptos(5) = "Ud"
CamposConceptos(6) = "Pres"

'### PREGUNTAS PRELIMINARES ###
'Pregunta al usuario qué tabla desea generar
Dim elegirTabla
elegirTabla = InputBox("1 - Árbol" & chr(13) & "2 - Conceptos","Tabla o ventana",1)

'Caso de que sea el árbol el elegido en la primera cuestión, pregunta qué tipo de naturalezas devolver
If elegirTabla = 1 then	
	Dim elegirNaturalezas
	elegirNaturalezas = InputBox("1 - Capítulos y partidas, naturalezas 4 y 5 " & chr(13) & "2 - Todo", "Ámbito" , 1)
End if 

'### COMIENZO DEL PROCESO ###
'Instancia de la po de Presto
Set po = GetObject("", "Presto.App.18") 
With po
	'Bloqueo de la pantalla de Presto mientras dure la ejecución, al final deberá desbloquearla con la instrucción contraria
	'Es especialmente necesario si se van a insertar datos en la po, pues la velocidad de ejecución se incrementa mucho
	.SetupdateScreen(0)

	If elegirTabla = 1 then  
		'asignación a la primera fila de datos de los nombres de los campos
		'nótese que la primera columna de datos es la 0, es decir, Campos empieza por 0
		For Campo = 0 to NumCampos
			Datos(0, Campo) = Campos(Campo + 1)
		Next
		'recorre el árbol por niveles, llamando al SubProceso que se encuentra encapsulado más adelante
		Recorre
	End If

	If elegirTabla = 2 then
		'asignación a la primera fila de datos de los nombres de los campos
		'nótese que la primera columna de datos es la 0, es decir, Campos empieza por 0
		For Campo = 0 to NumCampos
			Datos(0, Campo) = CamposConceptos(Campo + 1)
		Next
		'recorre la tabla de conceptos 
		Conceptos
	End If

	'### APERTURA DE EXCEL ###
	'abre Excel
	Set	Excel = CreateObject("Excel.Application")

	With Excel
		'agrega una hoja al libro
		.Workbooks.Add()
		'referencia a la primera hoja, (Sheets en inglés)
		set ExcelHoja = .Sheets(1)
		'se bloquea la visualización de la pantalla de Excel, para agilizar
		.Visible = False
		.Application.ScreenUpdating=False
		'se empieza a escribir en la fila 2, para escribir los títulos en la primera
		FilaExcel = 2
		'formato texto para que los códigos aunque sean numéricos se escriban como textos
		If FilaExcel>0 and x>0 then
		ExcelHoja.Range("B" & FilaExcel & ":C" & x).NumberFormat = "@"
		End if 
		
		If elegirTabla = 1 then
			'Recorre la variable Matriz, donde ya está leído el árbol de la po
			For x_ = 0 To x

				If elegirNaturalezas = 1 then
					'si la naturaleza del superior es 255, 0, o 4 (capítulos) y la naturaleza es menor o igual a 5,
					'o sea capítulos y partidas que cuelgan de capítulos:
					If (Matriz(x_,0)=255 or Matriz(x_,0)=0 or Matriz(x_,0)=4) And Matriz(x_,1)<=5 then
						'asignación a la variable Datos
						For Campo = 1 to NumCampos
							Datos(a+1, Campo-1 )= Matriz(x_, Campo)
						Next
						a = a+1
						FilaExcel = FilaExcel + 1
					End if
				End if
				
				if elegirNaturalezas = 2 then
					For Campo = 1 to NumCampos
						Datos(a+1, Campo-1)= Matriz(x_, Campo)
					Next
					a = a+1
					FilaExcel =FilaExcel + 1
				End if
			Next
		End if
		
		'tabla Conceptos ***
		If elegirTabla=2 then
			For x_ = 0 To x
				For Campo = 1 to NumCampos
					Datos(a+1, Campo-1)= Matriz(x_, Campo)
				Next
				a = a + 1
			Next 
		End if

		'se escribe de una vez en la celda indicada toda la información de la variable Datos
		if a>0 then ExcelHoja.Range("A" & 1).Resize(a, 8) = Datos
		'negrita para los capítulos
		For f=1 to x
		If Datos(f, 0) = 4 then
			ExcelHoja.Range("A" & f +1 & ":H" & f + 1 ).Font.Bold = True
		End if
		Next 
		'ajuste del ancho de columnas en Excel
		ExcelHoja.Columns("A:I").EntireColumn.AutoFit
		'formato numérico para Pres
		ExcelHoja.Range("H1:H" & x+1).NumberFormat = "#,##0.00"
		'se hace visible el libro de Excel
		.Application.ScreenUpdating=True
		.Visible = True
	End With
	.SetUpdateScreen(1)
End With
	
Sub Recorre()
	With po
	NivelMax=6
		a = 0
		xR = 0
		superior = "###"
		SetE(1)
		While .GetElement(1) = 0
			Lee(1)
			SetE(2)
			While .GetElement(2) = 0
				Lee(2)
				SetE(3)
				While .GetElement(3) = 0
					Lee(3)
					If NivelMax >= 4 Then
						SetE(4)
						While .GetElement(4) = 0
							Lee(4)
							If NivelMax >= 5 Then
								SetE(5)
								While .GetElement(5) = 0
									Lee(5)
									If NivelMax >= 6 Then
										SetE(6)
										While .GetElement(6) = 0
											Lee(6)
											SetE(7)
											While .GetElement(7) = 0
												Lee(7)
												SetE(8)
												While .GetElement(8) = 0
													Lee(8)
													SetE(9)
													While .GetElement(9) = 0
														Lee(9)
														SetE(10)
														While .GetElement(10) = 0
															Lee(10)
															SetE(11)
															While .GetElement(11) = 0
																Lee(11)
																SetE(12)
																While .GetElement(12) = 0
																	Lee(12)
																	SetE(13)
																	While .GetElement(13) = 0
																		Lee(13)
																		SetE(14)
																		While .GetElement(14) = 0
																			Lee(14)
																		wend
																	wend
																wend
															wend
														wend
													wend
												wend
											wend
										wend
									End If
								wend
							End If
						wend
					End If
				wend
			wend
		wend
	End With
End Sub

Sub SetE(n)
	With po
		If n > 1 Then superior = .GetFieldStr("Relaciones.CodInf") Else superior = "###"
		.SetElement n, "Relaciones", "Relaciones.CodSup", Comillas & superior & Comillas, "Conceptos.Nat!=219"
	End With
End Sub

Sub Lee(n)
	With po
		'naturaleza del superior
		'es importante leerlo porque si se muestran las partidas, deben mostrarse, normalmente, las que cuelgan directamente de capítulos y no las subpartidas
		Matriz(x, 0) = .EvalNum("Conceptos[Código==" & Comillas & .EvalStr("Relaciones.CodSup") & Comillas & "].Nat")
		'otros Campos 
		Matriz(x, 1) = .GetFieldNum("Conceptos.Nat")
		Matriz(x, 2) = .GetFieldStr("Relaciones.CodSup")
		Matriz(x, 3) = .GetFieldStr("Conceptos.Código")
		Matriz(x, 4) = .GetFieldStr("Conceptos.Código2")
		Matriz(x, 5) = .GetFieldStr("Conceptos.Resumen")
		Matriz(x, 6) = .GetFieldStr("Conceptos.Ud")
		Matriz(x, 7) = .GetFieldNum("Relaciones.CanPres")
		Matriz(x, 8) = .GetFieldNum("Conceptos.Pres")
	x = x + 1
	End with 
End sub
	
Sub Conceptos()
	With po
		'recorre la tabla de Conceptos
		'si desea filtrarlo por una naturaleza, cambie la máscara por el número de naturaleza correspondiente
		'4 Capítulos
		'5 partidas
		'6 Mano de po
		'7 Maquinaria
		'8 Materiales
		'9 Auxiliares
		'...
		'para filtrarlo por un rango de naturalezas debe usar el argumento selección, a la derecha de la máscara
		'por ejemplo:
		'.SetElement 1,"Conceptos", "Conceptos.Nat", """*""", Conceptos.Nat>=6 And Conceptos.Nat <=9
		'Nota: la máscara, al ser una clave primaria, es más eficiente, es decir, que si solo desea mostrar una naturaleza, use la máscara y no una selección
		.SetUpdateScreen(0)
		.SetElement 1,"Conceptos", "Conceptos.Nat", """*"""
		'inicio bucle
		While .GetElement(1)=0
			Matriz(x, 1) = .GetFieldNum("Conceptos.Nat")
			Matriz(x, 2) = .GetFieldStr("Conceptos.Código")
			Matriz(x, 3) = .GetFieldStr("Conceptos.Código2")
			Matriz(x, 4) = .GetFieldStr("Conceptos.Resumen")
			Matriz(x, 5) = .GetFieldStr("Conceptos.Ud")
			Matriz(x, 6) = .GetFieldNum("Conceptos.Pres")
			x = x + 1
		Wend
	.SetUpdateScreen(1)	
	End with 
end sub
