Comentario = "Localiza abreviaturas en los resúmenes de partidas"


Mascara = InputBox ("Se considera abreviatura lo que termine en punto y no tenga cifras"_
& vbNewLIne & vbNewLIne & "Máscara de códigos:", Comentario, "*")
If Mascara <>"" then
	Mascara = chr(34) & Mascara & chr(34)

	' TipoDeLista = MsgBox ("¿Lista formateada para usar en un complemento VBS?", vbYesNoCancel, Comentario)
	Orden = MsgBox ("¿Ordenadas por longitud decreciente?", vbYesNoCancel, Comentario)

	If Orden <> vbCancel then
		Set po = GetObject("", "Presto.App.18")      ' Accede a la po actual
		po.SetModal (1)
		' Conceptos que cumplan la máscara y al menos haya un punto 
		po.SetElement 1, "Conceptos", "Conceptos.Código", mascara, "strpos (Conceptos.Resumen,""."") && Conceptos.Nat == 5"

		Lista = " "

		While po.GetElement(1) = 0            
			Resumen = po.GetField ("Conceptos.Resumen")    
			' po.LogMsg vbNewLine&chr(34)&Resumen&chr(34), 0
			Resumen = Replace (Resumen, ",", ", ")
			Resumen = Replace (Resumen, ".", ". ")
			Resumen = Replace (Resumen, "/", "/ ")
			PuntoFinal = Right (Resumen, 1) = "."
			Puntos = Split(Resumen, ".")					' Separa el texto por puntos en una matriz
			For i = 0 To UBound(Puntos)
				Palabras = Split(Puntos(i)," ")				' Ahora separa por espacios
				If UBound(Palabras) >= 0 Then     			' Si hay alguna palabra
					Palabra = Palabras(UBound(Palabras))	' Elige la última, que será la del punto
					If Not TieneNumeros (Palabra) Then 					' Se descartan las que tengan cifras
						If i < UBound(Puntos) or PuntoFinal Then        ' Si no es el último paquete o bien habia punto al final
							If InStr (UCase(Lista), " "&UCase(Palabra)&" ") = 0 Then
								Lista = Lista & Palabra &" "	 
							End if 
						End if
					End if
				End If
			Next
		Wend

		Tabla = Split (Lista, " ")
		BubbleSort Tabla
		For i = 0 to UBound (Tabla)
			If Tabla(i) <>"" Then
				' If TipoDeLista = 6 Then     
				'	po.LogMsg ", "&chr(34)&Tabla (i)&","&chr(34)&"_", 0
				' Else
				po.LogMsg Tabla (i)&".", 0
				' End If
			end if
		Next

		po.LogEnd ' Para comprobar que ha terminado, en VBS no necesita Begin
		po.SetModal (0)
	End If
End If

Sub BubbleSort(arr)                      ' Algoritmo para ordenar una lista 
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If Orden = 6 Then		
				If Len(arr(i)) < Len(arr(j)) Then ' Por longitud
					temp = arr(i)
					arr(i) = arr(j)
					arr(j) = temp
				End If
            Else 
				If StrComp(arr(i), arr(j), vbTextCompare) = 1 Then  ' Alfabéticamente
					temp = arr(i)
					arr(i) = arr(j)
					arr(j) = temp
				End If
			End If
        Next
    Next
End Sub

Function TieneNumeros (Palabra)
    Dim TieneNumero
    TieneNumero = False
    For n = 1 To Len(Palabra)
        If IsNumeric(Mid(Palabra, n, 1)) Then
            TieneNumero = True
            Exit For
        End If
    Next
    TieneNumeros = TieneNumero
End Function

