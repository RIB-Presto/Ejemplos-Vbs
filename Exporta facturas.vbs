' áéíóú Vocales acentuadas para comprobar codificación Windows 1252
'El complemento genera las facturas en pantalla para luego poder ser exportadas a un archivo externo desde la ventana Mensajes de Presto
Winconta = True 'Indicar True o False si se quieren exportar los campos Winconta
Set po = GetObject("", "Presto.App.18")  
If Mid(po.EvalStr("_Version"), 1, 2) < 24 Then
	MsgBox("Versión de Presto incorrecta")
Else
	FechaPrimera = po.EvalStr("regxs(""Facturas"", ""Fecha"", 0, ""*"", ""%Facturas.Fecha"", ""Facturas.Exp == 0 && (Facturas.Estado == 0 || Facturas.Estado == 3)"")")
	If FechaPrimera <> "" Then
		Msg = "Exporta las facturas de la po con todos sus valores" & chr(10) & "G     Facturas" & chr(10) & "J      Suministros" & chr(10) & "V     Vencimientos" & chr(10) & "S     Entidades" & chr(10) & "D     Variables" & chr(10) & "El resultado se puede exportar desde la ventana de mensajes o copiarlo a Excel y otros programas."
		Respuesta = MsgBox(Msg, vbOKCancel, "Exporta facturas")
		If Respuesta = vbOK Then 
			po.SetModal(0)   ' Bloquear la ventana de Presto para impedir que se realicen otras acciones mientras se ejecuta el complemento
			Sep = chr(9)
			FechaIni = InputBox("Fecha primera factura" & chr(10) & "Dejar la fecha en blanco es lo mismo que cancelar","Exportar facturas",FechaPrimera)
			If FechaIni <> "" Then
				po.BeginRedo
				'No se actualiza la pantalla en Presto mientras dura la ejecución
				po.SetUpdateScreen(0)
				po.MsgClear
				po.MsgWrapText 0
				Dim ArrayEntidades()
				Dim Cont
				Dim PrimerIva
				Cont = 0
				PrimerIva = 0
				Dim Existe
				ReDim ArrayEntidades(0)
				FechaIni = po.EvalNum("convdate(""" & FechaIni &""")")
				'Exporta todas las facturas que no tengan en campo Exp marcado filtrando por la fecha
				po.SetElement 1, "Facturas", "Facturas.Fecha",,"Facturas.Exp==0 && (Facturas.Estado == 0 || Facturas.Estado == 3) && Facturas.Fecha >= " & FechaIni & ""
				While po.GetElement(1) = 0
					Nat = po.GetField ("Conceptos.Nat")
					RegistroGA = "G" 
					ClaveFactura = po.EvalStr ("Facturas.DocKey")
					Documento = po.GetField ("Facturas.Documento")
					Entidad = po.GetField ("Facturas.Entidad")
					Existe = CodigoExiste(ArrayEntidades, Entidad)
					If Not Existe Then
						'Si no existe, añade la entidad en la posición Cont
						Cont = Cont + 1
						ReDim Preserve ArrayEntidades(Cont)				
						ArrayEntidades(Cont) = Entidad
					End If		
					Fecha = po.GetField ("Facturas.Fecha")
					FechaFormateada = po.EvalStr(chr(39) & "%(DD/MM/Y)f" & chr(39) &"(" & Fecha &")")
					If po.GetField("Facturas.Emitido") = 0 Then
						Tipo = "R"
					Else 
						Tipo = "E"
					End If
					RegistroGA = RegistroGA & Sep & Documento & Sep & Entidad & Sep & FechaFormateada & Sep & Tipo
					RegistroGA = RegistroGA & Sep & po.GetField ("Facturas.BaseFac")							
					RegistroGB = po.GetField ("Facturas.RetFis")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.RetGar")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.IVA")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.ImpRetFis")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.ImpRetGar")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.Importe")
					Div = po.EvalStr("Conceptos[Nat==0].Divisa")
					RegistroGB = RegistroGB & Sep & Div	
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.TipoRetGar")
					RegistroGB = RegistroGB & Sep & "" & po.GetField ("Facturas.po") & ""
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.VencPte")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.VencPag")				
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.Nota")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.DestinoDef")
					RegistroGB = RegistroGB & Sep & po.GetField ("Facturas.CtaProveedores")

					'Marcar el campo Exp de la factura para que no vuelva a ser exportada
					po.SetField "Facturas.Exp", 1
					po.UpdateRecord ("Facturas") 		
					
					Fecha = Right (Fecha, 4) & Mid (Fecha ,4,2)  & Mid (Fecha ,1, 2)
					
					po.SetElement 2, "SumFactura","SumFactura.DocKey", chr(34) & ClaveFactura & chr(34)				
					RegistroJ = ""
					Mismoiva = True
					ivaant = 0
					PrimerIva = 0
					While po.GetElement(2) = 0
						RegistroJ = RegistroJ & "J" 
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Código")
						RegistroJ = RegistroJ & Sep & po.GetField ("Conceptos.Ud")
						RegistroJ = RegistroJ & Sep & po.GetField ("Conceptos.Resumen")
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Cantidad")
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.PrNeto")
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Importe")
						RegistroJ = RegistroJ & Sep & po.GetField ("Facturas.Documento")
						RegistroJ = RegistroJ & Sep & Entidad
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Destino")
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.po")
						RegistroJ = RegistroJ & Sep & po.EvalStr ("%Suministros.FecInput")
						iva = po.GetField ("Suministros.IVA")
						'Valores de PrimerIva 0 = Es el primer suministro, 1 = Resto de suministros que mantienten el mismo iva, 2 = Hay algún iva distinto y no es necesario seguir haciendo la comprobación
						If PrimerIva = 0 Then
							PrimerIva = 1
							ivaant = iva
						End If
						If PrimerIva = 1 Then
							If ivaant <> iva Then
								Mismoiva = False
								PrimerIva = 2
							End If
						End If	
						RegistroJ = RegistroJ & Sep & iva
						RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Nota")
						If Winconta = True Then
							RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.Precio")
							RegistroJ = RegistroJ & Sep & po.GetField ("Suministros.PorDto")
						End If
						RegistroJ = RegistroJ & Sep & po.GetField ("Conceptos.CtaProveedores")				
						RegistroJ = RegistroJ & vbNewLine
					Wend
					If Mismoiva = True Then
						po.MsgText RegistroGA & Sep & po.EvalNum ("Conceptos[Código==Facturas.Entidad].PorIVA") & Sep & RegistroGB & vbNewLine, 0
					End If
					If Mismoiva = False Then
						po.MsgText RegistroGA & Sep & Sep & Sep & RegistroGB & vbNewLine, 0
					End If
					'Si el proveedor es a origen no se muestran los suministros de la factura
					If po.EvalNum("Conceptos[Código==""" & Entidad & """].Nat") = 100 Then
						po.MsgText RegistroJ, 0
					End If	
					If po.EvalNum("Conceptos[Código==""" & Entidad & """].Nat") = 102 Then
						po.MsgText RegistroJ, 0					
					End If	
					po.SetElement 2, "Vencimientos",,, "Vencimientos.DocKey== " & chr(34)&ClaveFactura&chr(34)
					While po.GetElement(2) = 0 
						Registro = "V" 
						Fecha = po.EvalStr(chr(39) & "%(DD/MM/Y)f" & chr(39) &"(Vencimientos.Fecha)")
						Registro = Registro & Sep & Fecha
						Registro = Registro & Sep & po.GetField ("Vencimientos.Importe")
						Estado = po.GetField("Vencimientos.Estado")
						If Estado  = 0 Then
							EstadoVenc = "P"
						End If
						If Estado  = 1 Then
							EstadoVenc = "E"
						End If
						If Estado  = 2 Then
							EstadoVenc = "E"
						End If
						If Estado = 3 Then
							EstadoVenc = "P"
						End If
							Tipo = po.GetField ("Vencimientos.Tipo")
						If Tipo = 1 Then 
							TipoVenc = "RG" 
						End If
						If Tipo = 2 Then
							TipoVenc = "RF"				
						End If	
						If Tipo = 3 Then
							TipoVenc = "RF"
						End If				
						If Tipo = 0 Then 
							TipoVenc = "N"
						End If				
						Registro = Registro & Sep & EstadoVenc & Sep & TipoVenc
						Registro = Registro & Sep & po.GetField ("Vencimientos.Nota")
						Registro = Registro & Sep & po.GetField ("Vencimientos.Factura")
						Registro = Registro & Sep & po.GetField ("Vencimientos.Entidad")
						po.MsgText Registro & vbNewLine, 0

					Wend
				Wend		
				 'Exportamos los Conceptos tipo Proveedor, Proveedor a origen y Promotor
				For x = 1 to Cont 
					If po.FindEqual("Conceptos", "Conceptos.Código", ArrayEntidades(x)) = 0 Then
						Registro = "S"
						Registro = Registro & Sep & po.GetField("Conceptos.Código")
						Registro = Registro & Sep & po.GetField("Conceptos.Resumen")
						Registro = Registro & Sep & po.GetField("Conceptos.NIF")
						Registro = Registro & Sep & po.GetField("Conceptos.Dirección")
						Registro = Registro & Sep & po.GetField("Conceptos.Teléfono")
						'Registro = Registro & Sep & po.GetField("Conceptos.Teléfono2")						
						Registro = Registro & Sep & po.GetField("Conceptos.Título")
						Registro = Registro & Sep & po.GetField("Conceptos.Contacto")
						Registro = Registro & Sep & po.GetField("Conceptos.Resumen2")
						Registro = Registro & Sep & po.GetField("Conceptos.Ciudad")
						Registro = Registro & Sep & po.GetField("Conceptos.Provincia")
						Registro = Registro & Sep & po.GetField("Conceptos.CodPostal")
						Registro = Registro & Sep & po.GetField("Conceptos.Correo")
						Registro = Registro & Sep & po.GetField("Conceptos.Teléfono3")
						Registro = Registro & Sep & po.GetField("Conceptos.CtaProveedores")
					End If
					po.MsgText Registro&vbNewLine, 0
				Next
				If Winconta = True Then
					'Obtenemos todos los valores de las variables de la po que queremos exportar. Se pueden añadir más en caso de necesidad
					po.SetElement 1, "Conceptos","Código",, "Conceptos.Nat == 0"
					While po.GetElement(1) = 0
						With po
							Var = "CtaClientes"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaDescuentos"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaIvaRepercutido"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaIvaSoportado"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaManopo"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaProveedores"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaRetFisCliente"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaRetFisProveedor"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
							Var = "CtaSubContra"
							Val = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Valor")
							Desc = .EvalStr("Variables[Guid==varvaluekey(""" & Var & """,1,"""")].Descripción")
							po.MsgText "D" & Sep & Var & Sep & Val & Sep & Desc & vbNewLine, 0
						End With
					Wend
					
				End If
			End If			
	
			'Finalizamos el deshacer
			po.EndRedo	
			'se permite la actualización de la pantalla
			po.SetUpdateScreen(1)
			'se actualiza la pantalla
			po.UpdateScreen()
			po.SetModal(1) ' Se desbloquea la pantalla
			 

		End If	
	Else 
		Respuesta = MsgBox("La po no contiene facturas", vbOKOnly, "Exporta facturas")
	End If	
End If	

Function CodigoExiste(arr, entidad)
    On Error Resume Next ' Si hay un fuera de rango, se la salta
    For i = 0 To UBound(arr)
        If arr(i) = entidad Then
            CodigoExiste = True
            Exit Function
        End If
    Next
    CodigoExiste = False
    On Error GoTo 0 ' Desactivo el control de errores
End Function
