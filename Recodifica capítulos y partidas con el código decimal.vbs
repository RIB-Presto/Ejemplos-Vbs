Descripcion = "Crea códigos de la forma '002.012.045' en base al código EDT para los conceptos de tipo capítulo y partida"
 ' Para la codificación "2.11.3" basta con copiar y pegar la columna EDT en el Código
 ' áéíóú Para comprobar Windows 1252 
 
' VALORES QUE SE PUEDEN CAMBIAR

Relleno = "0"	    ' Caracteres para rellenar a la izquierda
Longitud = 2        ' Longitud de cada subcódigo, entre 2 y 6 sería lo normal
Separador = "."		' Puede ser otro carácter admitido en un código, como " ", "-", "_", "·"¨, "(", ")", o nulo
Mascara = """*"""   ' Poner a la izquierda del asterisco, actúa sobre los códigos

' Ejemplos
' Relleno = "0", Longitud = 4, Separador = "."		0010.0003.0014
' Relleno = "0", Longitud = 3, Separador = " "		010 003 014
' Relleno = "0", Longitud = 4, Separador = "··"	010··003··014
' Relleno = " ", Longitud = 4, Separador = "."		10.  3. 14
' Relleno = "0", Longitud = 4, Separador = "."			0010.003.0014.001
' Relleno = " ", Longitud = 3, Separador = "."		10.  3. 14.  1

For i =  1 to 12
	Relleno = Relleno & Relleno
Next

Set po = GetObject("", "Presto.App.18")      ' Accede a la po desde donde se ejecuta

Mensaje = Descripcion & vbNewLine & vbNewLine
Mensaje = Mensaje & "Dentro del código VBS puede modificar:" & vbNewLine
Mensaje = Mensaje & "    Caracteres para rellenar a la izquierda" & vbNewLine
Mensaje = Mensaje & "    Longitud de cada subcódigo" & vbNewLine
Mensaje = Mensaje & "    Separador" & vbNewLine & vbNewLine& vbNewLine
Mensaje = Mensaje & "0: Generar y mostrar como mensajes" & vbNewLine
Mensaje = Mensaje & "1: Generar y sustituir los códigos" & vbNewLine
Mensaje = Mensaje & "2: Generar y rellenar Código2" & vbNewLine 

Accion = InputBox(Mensaje, Descripcion, 0)

If IsNumeric (Accion) and Accion <> "" Then 
	If Accion = 0 or Accion = 1 or Accion = 2  Then 
		' Conceptos que tengan Relaciones.EDT, `partidas o capítulos, cuyo superior no es un contrato
		Filtro = "Relaciones[CodInf==Conceptos.Código].EDT != """" && (Conceptos.Nat == 4 || Conceptos.Nat ==5) && Conceptos[Código==Relaciones.CodSup].TipoCoste != 6" ' && Conceptos[Código==Relaciones.CodSup].Nat == 4"   
		PrimeraVez = True
		po.SetElement 1, "Conceptos", "Conceptos.Código", Mascara , Filtro
		While po.GetElement(1) = 0                    
			Nat = po.GetField ("Conceptos.Nat" )         
			Codigo = po.GetField ("Conceptos.Código" )
			PosCodigo = po.GetPos("Conceptos")			' Posicionamiento de la primera búsqueda de conceptos
			EDT = po.EvalStr ("Relaciones[CodInf==Conceptos.Código].EDT")
			SubCodigos = Split(EDT, ".")					' Separa por puntos en una tabla
			ReDim NuevaParte(UBound(SubCodigos))			' Número de subcódigos
			For i = 0 To UBound(SubCodigos)
				NuevaParte(i) = Right(Relleno & SubCodigos(i), Longitud) ' Añade los caracteres por izquierda y corta a la longitud deseada
				EDT = Join(NuevaParte, Separador)		' Vuelve a unir los SubCodigos con el nuevo separador
			Next
			If Accion = 0 Then 
			po.LogMsg (Codigo & vbTab &"["&EDT &"]"), 0   ' Sólo mostrar los códigos
			Else 
				If PrimeraVez = True Then
					po.LogBegin ""
					po.SetModal 0
					po.BeginRedo
					po.SetUpdateScreen 0
					PrimeraVez = False
				End if
				If Accion = 1 Then 
					If Codigo <> EDT Then
						'Comprobar si el código del concepto coincide con el del EDT, si es igual no se hace nada
						po.SetElement 2, "Conceptos", "Conceptos.Código", """" & EDT & """"
						'Comprobar si el código EDT ya existe en la po, en cuyo caso se renombra					
						While po.GetElement(2) = 0
							Cod = po.GetField ("Conceptos.Código")
							If Cod = EDT Then
								po.Rename "Conceptos.Código", Cod + "_OLD"
							End If
						Wend
						'Recuperamos la posición de la primera búsqueda
						po.FindPos "Conceptos", "Conceptos.Código", PosCodigo
						'Recodificamos el código	
						po.Rename "Conceptos.Código", EDT      ' Para cambiar el Código, el campo clave necesita la función Rename
					End If
				Else  
					po.SetField "Conceptos.Código2", EDT   ' Para rellenar Código2
					po.UpdateRecord ("Conceptos")  			
				End if
			End if
		Wend
		If PrimeraVez = False Then
			po.EndRedo
			po.SetModal 1
			po.LogEnd		
			po.SetUpdateScreen 1
			po.UpdateScreen
		End If
	End If
End If
