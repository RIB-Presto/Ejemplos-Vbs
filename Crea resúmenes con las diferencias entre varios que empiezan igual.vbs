Descripcion = "Genera resúmenes a partir del texto de los conceptos seleccionados, manteniendo el principio y buscando la primera diferencia"

Mensaje = Descripcion & vbCrLf
Mensaje = Mensaje & vbCrLf & "Aplíquelo una vez por cada grupo que tenga un texto inicial común"
Mensaje = Mensaje & vbCrLf & "Se puede fijar el número de palabras a mantener al principio"
Mensaje = Mensaje & vbCrLf & "Se puede enviar como mensaje o sustituir el Resumen"
Mensaje = Mensaje & vbCrLf
Mensaje = Mensaje & vbCrLf & "Dados los textos:"
Mensaje = Mensaje & vbCrLf & "Pilar conformado con perfil tubular cuadrado, tipo S355 J2H 250x12 mm"
Mensaje = Mensaje & vbCrLf & "Pilar conformado con perfil tubular circular, tipo S355 J2H 273x12 mm"
Mensaje = Mensaje & vbCrLf & "Pilar conformado con perfil tubular circular, tipo S275 J0H 273x6 mm"
Mensaje = Mensaje & vbCrLf & "Pilar conformado con perfil tubular cuadrado, tipo S275 J0H 250x4 mm"
Mensaje = Mensaje & vbCrLf
Mensaje = Mensaje & vbCrLf & "Manteniendo una palabra se generan los siguientes resúmenes:"
Mensaje = Mensaje & vbCrLf & "Pilar cuadrado, tipo S355 J2H RHS 250x12 mm "
Mensaje = Mensaje & vbCrLf & "Pilar circular, tipo S355 J2H CHS 273x12 mm "
Mensaje = Mensaje & vbCrLf & "Pilar circular, tipo S275 J0H CHS 273x6 mm "
Mensaje = Mensaje & vbCrLf & "Pilar cuadrado, tipo S275 J0H RHS 250x4 mm "
Mensaje = Mensaje & vbCrLf
Mensaje = Mensaje & vbCrLf

Dim Codigos (99)
Dim Textos ()
Dim Resumenes ()
PrimeraVez = True

Set po = GetObject("", "Presto.App.18") 

First = 1										' Comprueba si hay selección y lee
NumTextos = -1
Do While po.GetSelection(First, "Conceptos") = 0 and NumTextos < 99    
    First = 0
	NumTextos = NumTextos + 1
	Redim Preserve Textos(NumTextos)	
	Redim Preserve Resumenes(NumTextos)	
	Codigos(NumTextos) = po.GetField ("Conceptos.Código")
    Resumenes (NumTextos)  = po.GetField ("Conceptos.Resumen")
    Textos(NumTextos)  = po.GetText ("Conceptos.Texto")
Loop

If NumTextos < 1  Then
	MsgBox Mensaje & "Seleccione dos o más conceptos"&vbNewLine,, Descripcion
Else	
	Referencia = InputBox("1: Leer del resumen" & vbNewLine &"2: Leer del texto" & vbNewLIne, Descripcion, 1)
	If IsNumeric (Referencia) and Referencia <>"" Then 
		If Referencia = 1 then
			for i = 0 to Ubound (Textos)
				Textos(i) = Resumenes(i)
			Next
		End If
		
		NumPalabraDiferente = BuscaPosicionDiferente (Textos)
		' po.msgtext NumPalabraDiferente & vbNewline, 2
		If NumPalabraDiferente = 0 Then 
			po.LogMsg "No hay palabras comunes", 2  
		Else
					
			palabras = Split(textos(0), " ")
			For i = 0 to NumPalabraDiferente -1 
				prefijoComun = prefijoComun & " "& palabras (i)
			Next
			
			Mensaje = NumPalabraDiferente &" " 					' Pregunta palabras a mantener
			If NumPalabraDiferente = 1 Then 
				Mensaje = Mensaje & "Palabra común"
			Else
				Mensaje = Mensaje & "Palabras comunes"
			End If
			Mensaje = Mensaje & vbNewLine & vbNewLine & prefijoComun & vbNewLine & vbNewLine
			Mensaje = Mensaje & "Número de palabras que desea mantener" & vbNewLine & vbNewLine
				
			NumPalabrasMantener =  InputBox(Mensaje, Descripcion, 3)
			If NumPalabrasMantener <> "" 	Then 
				If IsNumeric(NumPalabrasMantener) Then 
					NumPalabrasMantener = CInt (NumPalabrasMantener)
					If NumPalabrasMantener < 0 or NumPalabrasMantener > 99 then 
						NumPalabrasMantener = 0
					End if
				End if
						
				Destino = InputBox("1: Generar mensajes" & vbNewLine &"2: Modificar el Resumen" & vbNewLIne, Descripcion, 1)
				If Destino <> ""	Then 
					If IsNumeric (Destino) Then 
						If Destino <> 1 then 
							Destino = 2
						End If
					Else
						Destino = 1
					End if
							
					MaxPalabras = 100				' Crea la matriz TextoAux de textos y palabras
					ReDim TextoAux(NumTextos, MaxPalabras) 
					Dim palabras
					NumMaxPalabras = 0
					For tex = 0 To NumTextos 	
						palabras = Split(textos(tex), " ")
						For pal = 0 To UBound(palabras)
							TextoAux(tex,pal) = palabras (pal)
							if  UBound(palabras) > NumMaxPalabras Then NumMaxPalabras = UBound(palabras)
						Next
					Next
					ComponeTextos
				End If
			End IF
			If PrimeraVez = False Then	' Lanza el fin del deshacer si se lanzó el inicio
				po.LogEnd
				po.SetModal 1
				po.EndRedo
				po.SetUpdateScreen 1
				po.UpdateScreen
			End If
		End if
	End If
End If

Sub ComponeTextos
	For tex = 0 to NumTextos 							'  Monta cada texto
		pal = 0
		textos(tex) = ""
		While pal <= NumMaxPalabras
			If pal < NumPalabrasMantener or pal >= NumPalabraDiferente then 
				textos (tex) = textos (tex) &" "& TextoAux (tex, pal)
				End If
			pal = pal + 1
		Wend
		If left (textos (tex) , 1) =" " then textos (tex) = Mid (textos(tex), 2)
		Actualiza
	Next	
End Sub

Sub Actualiza
	Codigo = Codigos(tex)
	Resumen = Textos(tex)
	Posicion = po.FindEqual ("Conceptos", "Conceptos.Código", codigo) '  Busca el concepto
	If Destino = 1 then
		po.LogMsg Resumen, 0   ' Recomendable para pruebas
	Else
		po.SetField "Conceptos.Resumen", Resumen   
	End If
		If PrimeraVez = True Then	' Lanza el inicio de estas funciones justo cuando es necesario
			po.LogBegin ""
			po.SetModal 0
			po.BeginRedo
			po.SetUpdateScreen 0
			PrimeraVez = False
		End If
	po.UpdateRecord ("Conceptos")  
End Sub	

Function BuscaPosicionDiferente (Textos)
' Separar cada texto en palabras y encontrar la primera posición de diferencia
Dim minLongitud, i, j, posicionDiferente
Dim palabras 
minLongitud = 1000000 ' Un número grande
posicionDiferente = -1 ' Inicializa como -1, indicando que aún no se ha encontrado diferencia

' Determina la menor longitud de las matrices de palabras para evitar errores de índice
For i = 0 To UBound(textos)
    palabras = Split(textos(i), " ")
    If UBound(palabras) < minLongitud Then
        minLongitud = UBound(palabras)
    End If
	' po.MsgText i &": "& minLongitud & vbNewLine, 1
Next

' Compara las palabras en cada posición
For i = 0 To minLongitud
    Dim palabraActual
    palabraActual = ""
    For j = 0 To UBound(textos)
        palabras = Split(textos(j), " ")
        If j = 0 Then
            palabraActual = palabras(i)
        ElseIf StrComp(palabraActual, palabras(i), vbTextCompare) <> 0 Then
            posicionDiferente = i
            Exit For
        End If
    Next
    If posicionDiferente <> -1 Then
        Exit For
    End If
Next
BuscaPosicionDiferente = PosicionDiferente
End Function