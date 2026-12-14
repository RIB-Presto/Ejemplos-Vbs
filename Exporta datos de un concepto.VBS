' áéíóú Vocales acentuadas para comprobar codificación Windows 1252

' po.LogMsg Tabla (i)&".", 0  -> 0 Es color 0:negro, 1:azul, 2:rojo

Descripcion = "Lista datos de un concepto"

Mensaje = Descripcion & vbCrLf
Mensaje = MsgBox("En la ventana Mensajes se visualiza la lista de datos del concepto seleccionado, desde la cual puede ser exportada a un archivo externo de Presto." & vbCrLf & vbCrLf & "En azul se muestran los títulos, en negro se muestran los datos y en rojo los resultados que requieran de atención.", vbOKCancel, Descripcion)


If Mensaje = vbOK Then

	'Crea el objeto Presto
	Set po = GetObject("", "Presto.App.18")  

	'Declara todas las funciones de po.
	With po  
		If Mid(.EvalStr("_Version"), 1, 2) < 24 Then
			MsgBox("Versión de Presto incorrecta")
		Else
			.MsgClear  'Elimina la información de la ventana Mensajes 'Sólo desde Presto 24.01
			.MsgWrapText 0  'No ajusta el texto al ancho de la ventana
				
			' Comprueba si hay selección y lee el primer registro de la selección
			First = 1	
			If .GetSelection(First,"Relaciones") <> 0 Then
				MsgBox ("No hay un concepto seleccionado")
			Else	
				.MsgSetTabs "4.5;8;13.5;17;21;24;28.5;32;35;40;43;48;51;56;59;64;67;72"
				.MsgText "Código" & vbTab, 1
				.MsgText .GetField ("Relaciones.CodInf") & vbTab, 0 
				.MsgText "Resumen" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Resumen") & vbNewLine, 0
				.MsgText "Código2" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Código2") & vbTab, 0 
				.MsgText "Resumen2" & vbTab, 1 
				.MsgText .EvalStr("Conceptos[Código==Relaciones.CodInf].Resumen2") & vbNewLine, 0
				.MsgText "Origen" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Origen") & vbTab, 0
				.MsgText "Categoría" & vbTab, 1
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].Categoría") & vbNewLine, 0
				.MsgText "EDT" & vbTab, 1
				.MsgText .GetField ("Relaciones.EDT") & vbTab, 0
				.MsgText "Camino" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Camino") & vbNewLine, 0
				.MsgText "CategoríaBIM" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].CategoríaBIM") & vbTab, 0
				.MsgText "FamiliaBIM" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].FamiliaBIM") & vbNewLine, 0
				.MsgText "CódigoBIM" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].CódigoBIM") & vbTab, 0
				.MsgText "TipoBIM" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TipoBIM") & vbNewLine, 0
				.MsgText "Tag" & vbTab, 1				
				.MsgText CheckMarcado (.EvalStr ("Conceptos[Código==Relaciones.CodInf].Tag")) & vbTab, 0
				.MsgText "TexComentario" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TexComentario") & vbNewLine, 0
				.MsgText "Exp" & vbTab, 1
				.MsgText CheckMarcado (.EvalStr ("Conceptos[Código==Relaciones.CodInf].Exp")) & vbTab, 0
				.MsgText "TexN" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TexN") & vbNewLine, 0
				.MsgText "Info" & vbTab, 1
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].Info") & vbTab, 0
				.MsgText "TexLongitud" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TexLongitud") & vbNewLine, 0
				.MsgText "Clase" & vbTab, 1
				claseConcepto = .EvalStr ("Conceptos[Código==Relaciones.CodInf].Clase")
				Select Case claseConcepto
					Case 0
						.MsgText "Precio" & vbTab, 0
					Case 1
						.MsgText "Q+" & vbTab, 0
					Case 2
						.MsgText "Entidad" & vbTab, 0
					Case 3
						.MsgText "Otros" & vbTab, 0
					Case -1
						.MsgText "Sin precio" & vbTab, 0
				End Select
				.MsgText "TexAnchura" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TexAnchura") & vbNewLine, 0
				.MsgText "Nat" & vbTab, 1
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].Nat") & vbTab, 0
				.MsgText "TexAltura" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].TexAltura") & vbNewLine, 0
				.MsgText "NumInf" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].NumInf") & vbTab, 0
				.MsgText "Fórmula" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Fórmula") & vbNewLine, 0
				.MsgText "NumSup" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].NumSup") & vbTab, 0
				.MsgText "RedParc" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].RedParc") & vbNewLine, 0
				.MsgText "TipoDurUnit" & vbTab, 1
				If  .EvalStr ("Conceptos[Código==Relaciones.CodInf].TipoDurUnit") = 0 Then
					.MsgText "Normal" & vbTab, 0
				Else
					.MsgText "Bloqueado" & vbTab, 0
				End If
				.MsgText "DurUnit" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].DurUnit") & vbNewLine, 0
				.MsgText "TipoConsumo" & vbTab, 1
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].TipoConsumo") & vbTab, 0
				.MsgText "Producción" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Producción") & vbNewLine, 0
				.MsgText "Archivo" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Archivo") & vbNewLine & vbNewLine, 0
				
				.MsgText "Estado" & vbTab, 1
				estadoConcepto = .EvalStr ("Conceptos[Código==Relaciones.CodInf].Estado")
				Select Case estadoConcepto
					Case 0
						.MsgText "Normal" & vbNewLine, 0
					Case 1
						.MsgText "Pendiente" & vbNewLine, 0
					Case 2
						.MsgText "Anulado" & vbNewLine, 0
					Case 3
						.MsgText "Aprobado" & vbNewLine, 0
				End Select			
				
				'MUESTRA VALORES DE FECHA Y HORA
				.MsgText "Fecha" & vbTab, 1
				.MsgText FormateaFecha (.EvalNum ("Conceptos[Código==Relaciones.CodInf].Fecha")) & vbTab, 0
			
				.MsgText "FechaHora" & vbTab, 1
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].FechaHora") & vbNewLine, 0 
				
				.MsgText "FechaNegro" & vbTab, 1
				.MsgText FormateaFecha (.EvalNum ("Conceptos[Código==Relaciones.CodInf].FechaNegro")) & vbTab, 0
				
				.MsgText "FechaHoraNegro" & vbTab, 1				
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].FechaHoraNegro") & vbNewLine, 0 
				
				.MsgText "FechaRojo" & vbTab, 1
				.MsgText FormateaFecha (.EvalNum ("Conceptos[Código==Relaciones.CodInf].FechaRojo")) & vbTab, 0
				
				.MsgText "UsrVerde" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].UsrVerde") & vbNewLine, 0
				
				.MsgText "FechaVerde" & vbTab, 1
				.MsgText FormateaFecha (.EvalNum ("Conceptos[Código==Relaciones.CodInf].FechaVerde")) & vbTab, 0
				
				.MsgText "FechaHoraVerde" & vbTab, 1				
				.MsgText .EvalStr ("%Conceptos[Código==Relaciones.CodInf].FechaHoraVerde") & vbNewLine, 0
				
				.MsgText "FechaGris" & vbTab, 1
				.MsgText FormateaFecha (.EvalNum ("Conceptos[Código==Relaciones.CodInf].FechaGris")) & vbNewLine & vbNewLine, 0
				'FIN MUESTRA VALORES DE FECHA Y HORA
				
				.MsgText "CodPostal" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].CodPostal") & vbTab, 0 
				.MsgText "Dirección" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Dirección") & vbNewLine, 0
				.MsgText "SupCons" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].SupCons") & vbTab, 0
				.MsgText "Ciudad" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Ciudad") & vbNewLine, 0
				.MsgText "Teléfono" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Teléfono") & vbTab, 0
				.MsgText "Provincia" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Provincia") & vbNewLine, 0
				.MsgText "Teléfono2" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Teléfono2") & vbTab, 0
				.MsgText "País" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].País") & vbNewLine, 0
				.MsgText "Teléfono3" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Teléfono3") & vbTab, 0
				.MsgText "Correo" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Correo") & vbNewLine, 0
				.MsgText "NIF" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].NIF") & vbTab, 0
				.MsgText "Contacto" & vbTab, 1 
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Contacto") & vbNewLine, 0
				.MsgText "Grupo" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Grupo") & vbNewLine, 0
				.MsgText "Proveedor" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Proveedor") & vbNewLine, 0
				.MsgText "CtaProveedores" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].CtaProveedores") & vbNewLine, 0
				.MsgText "DíaPago1" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].DíaPago1") & vbTab, 0
				.MsgText "DíaPago2" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].DíaPago2") & vbNewLine & vbNewLine, 0
				
				.MsgText "NumPro" & vbTab, 1 
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].NumPro") & vbNewLine, 0
				.MsgText "Cont" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].Cont") & vbTab, 0
				.MsgText "ContPte" & vbTab, 1 
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].ContPte") & vbNewLine, 0
				.MsgText "MedCont" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].MedCont") & vbTab, 0
				.MsgText "SigmaCont" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].SigmaCont") & vbNewLine, 0
				.MsgText "MinCont" & vbTab, 1 
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].MinCont") & vbNewLine, 0
				.MsgText "MedOfer" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].MedOfer") & vbTab, 0
				.MsgText "SigmaOfer" & vbTab, 1 
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].SigmaOfer") & vbNewLine, 0
				.MsgText "BaseMed" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].BaseMed") & vbTab, 0
				.MsgText "BaseMin" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].BaseMin") & vbNewLine, 0
				.MsgText "MedPrec" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].MedPrec") & vbTab, 0
				.MsgText "SigmaPrec" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].SigmaPrec") & vbNewLine & vbNewLine, 0
				
				'CANTIDADES TOTALES DE LAS ESTRUCTURAS
				.MsgText "CanTotPres" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotPres") & vbTab, 0
				.MsgText "TotPres" & vbTab, 1 
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].TotPres,2)") & vbNewLine, 0
				.MsgText "CanTotCert" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotCert") & vbTab, 0
				.MsgText "TotCert" & vbTab, 1 
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].TotCert,2)") & vbNewLine, 0
				.MsgText "CanTotObj" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotObj") & vbTab, 0
				.MsgText "TotObj" & vbTab, 1 
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].TotObj,2)") & vbNewLine, 0
				.MsgText "CanTotPlan" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotPlan") & vbTab, 0
				.MsgText "TotPlan" & vbTab, 1 
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].TotPlan,2)") & vbNewLine, 0
				.MsgText "CanTotReal" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotReal") & vbTab, 0
				.MsgText "TotReal" & vbTab, 1 
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].TotReal,2)") & vbNewLine, 0
				.MsgText "CanTotTeor" & vbTab, 1 
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanTotTeor") & vbNewLine & vbNewLine, 0
				' FIN CANTIDADES TOTALES DE LAS ESTRUCTURAS
				
				'CANTIDADES TOTALES DEL SUMINISTRO
				.MsgText "CanContratos" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanContratos") & vbTab, 0			
				.MsgText "Contratos" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Contratos") & vbNewLine, 0
				.MsgText "CanCompras" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanCompras") & vbTab, 0
				.MsgText "Compras" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Compras") & vbNewLine, 0
				.MsgText "CanPedidos" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanPedidos") & vbTab, 0
				.MsgText "Pedidos" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Pedidos") & vbNewLine, 0
				.MsgText "CanEntregas" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanEntregas") & vbTab, 0			
				.MsgText "Entregas" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Entregas") & vbNewLine, 0
				.MsgText "CanFacturas" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanFacturas") & vbTab, 0
				.MsgText "Facturas" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Facturas") & vbNewLine, 0
				.MsgText "CanExistencias" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CanExistencias") & vbTab, 0
				.MsgText "FacCli" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].FacCli") & vbNewLine & vbNewLine, 0			
				'FIN CANTIDADES TOTALES DEL SUMINISTRO
				
				.MsgText "IVA" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].IVA") & vbTab, 0			
				.MsgText "IVACli" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].IVACli") & vbNewLine, 0
				.MsgText "RetFis" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RetFis") & vbTab, 0
				.MsgText "RetFisCli" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RetFisCli") & vbNewLine, 0
				.MsgText "RetGar" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RetGar") & vbTab, 0
				.MsgText "RetGarCli" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RetGarCli") & vbNewLine, 0
				.MsgText "Cobro" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Cobro") & vbTab, 0			
				.MsgText "CobroPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CobroPte") & vbNewLine, 0
				.MsgText "Pago" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Pago") & vbTab, 0
				.MsgText "PagoPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PagoPte") & vbNewLine & vbNewLine, 0
				
				.MsgText "Divisa" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Divisa") & vbTab, 0
				.MsgText "IPC" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].IPC") & vbNewLine, 0
				.MsgText "Ud" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].Ud") & vbTab, 0			
				.MsgText "UdAlt" & vbTab, 1
				.MsgText .EvalStr ("Conceptos[Código==Relaciones.CodInf].UdAlt") & vbNewLine, 0
				.MsgText "UdAltFactor" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].UdAltFactor") & vbTab, 0
				.MsgText "PresUdAlt" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PresUdAlt") & vbNewLine & vbNewLine, 0				
				
				'ESTRUCTURA DE PRECIOS			
				.MsgText  vbTab & vbTab & "PRECIO DE PRESUPUESTO" & vbTab & vbTab & "COSTE ESTIMADO" & vbTab & vbTab & "COSTE REAL" & String(8, vbTab) & "NATURALEZAS" & vbNewLine, 1
				
				.MsgText  vbTab & vbTab & "Pres" & vbTab, 1  
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].Pres") & vbTab, 0
				.MsgText "Obj" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].Obj") & vbTab, 0
				.MsgText "Real" & vbTab, 1			
				.MsgText .Evalnum ("round(Conceptos[Código==Relaciones.CodInf].Real,2)") & vbNewLine & vbNewLine, 0
				
				'MEDICIONES DE PROYECTO
				.MsgText "MEDICIONES DE PROYECTO" & vbNewLine, 1  

				.MsgText "CanIniPres" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanIni[1]") & vbTab, 0
				.MsgText "PresIni" & vbTab, 1
				.MsgText .Evalnum ("Conceptos[Código==Relaciones.CodInf].PresIni") & vbTab, 0
				.MsgText "ImpPresIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPresIni,2)") & String(9, vbTab), 0 
				.MsgText "MaqPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MaqPres") & vbNewLine, 0			
				.MsgText "CanPresMod" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanMod[1]") & vbTab, 0
				.MsgText "PresMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PresMod")  & vbTab, 0 
				.MsgText "ImpPresMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPresMod,2)") & String(9, vbTab), 0		
				.MsgText "MatPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MatPres") & vbNewLine, 0			
				.MsgText "CanPres" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanPres") & vbTab, 0
				.MsgText "Pres" & vbTab, 1
				.MsgText .GetField ("Conceptos.Pres") & vbTab, 0
				.MsgText "ImpPres" & vbTab, 1
				.MsgText .Evalnum ("Relaciones.ImpPres") & String(9, vbTab), 0
				.MsgText "MdoPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MdoPres") & vbNewLine, 0			
				.MsgText "CanPresPte" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanPte[1]") & vbTab, 0
				.MsgText "PresPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PresPte") & vbTab, 0
				.MsgText "ImpPresPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPresPte,2)") & String(9, vbTab), 0			
				.MsgText "OtrPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].OtrPres") & vbNewLine, 0
				.MsgText String(14, vbTab) & "SubPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].SubPres") & vbNewLine, 0				
				
				'MEDICIONES DE CERTIFICACIÓN
				.MsgText "CANTIDAD CERTIFICADA" & vbTab & vbTab & "CERTIFICACIÓN" & vbNewLine, 1 
				
				.MsgText "CanIniCert" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanIni[2]") & vbTab, 0
				.MsgText "CertIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CertIni") & vbTab, 0
				.MsgText "ImpCertIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpCertIni,2)") & String(9, vbTab), 0 			
				.MsgText "MaqCert" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MaqCert") & vbNewLine, 0		
				.MsgText "CanCertMod" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanMod[2]") & vbTab, 0
				.MsgText "CertMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CertMod") & vbTab, 0
				.MsgText "ImpCertMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpCertMod,2)") & String(9, vbTab), 0 			
				.MsgText "MatCert" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MatCert") & vbNewLine, 0
				.MsgText "CanCertPte" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanPte[2]") & vbTab, 0
				.MsgText "CertPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CertPte") & vbTab, 0
				.MsgText "ImpCertPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpCertPte,2)") & String(9, vbTab), 0 			
				.MsgText "MdoCert" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MdoCert") & vbNewLine, 0		
				.MsgText "CanCert" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanCert") & vbTab, 0
				.MsgText "Cert" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Cert") & vbTab, 0
				.MsgText "ImpCert" & vbTab, 1 
				'Si Importe de certificación mayor de presupuestado, se muestra en rojo
				If  .GetField ("Relaciones.ImpCert") > .GetField ("Relaciones.ImpPres") Then
					color = 2
				Else
					color = 0
				End If
				.MsgText .GetField ("Relaciones.ImpCert") & String(9, vbTab), color
				.MsgText "OtrCert"  & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].OtrCert") & vbNewLine, 0				
				.MsgText "CanCertAnt" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanCertAnt") & vbTab, 0
				.MsgText "CertAnt" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CertAnt") & vbTab, 0
				.MsgText "ImpCertAnt" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpCertAnt,2)") & String(9, vbTab), 0 			
				.MsgText "SubCert" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].SubCert") & vbNewLine, 0		
				.MsgText "CanCertAct" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanCertAct") & vbTab, 0
				.MsgText "CertAct" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].CertAct") & vbTab, 0
				.MsgText "ImpCertAct" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpCertAct,2)") & vbNewLine & vbNewLine, 0 				
				
				'MEDICIONES DE OBJETIVO
				.MsgText "MEDICIÓN REVISADA" & vbTab & vbTab & "PRODUCCIÓN TOTAL ESTIMADA" & String(4, vbTab) & "COSTE TOTAL ESTIMADO" & String(4, vbTab) & "COSTE TOTAL RECALCULADO" & vbNewLine, 1 
				
				.MsgText "CanIniObj" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanIni[4]") & vbTab, 0
				.MsgText "ObjPresIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjPresIni") & vbTab, 0
				.MsgText "ImpObjPresIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjPresIni,2)") & vbTab, 0
				.MsgText "ObjIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjIni") & vbTab, 0
				.MsgText "ImpObjIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjIni,2)") & vbTab, 0			
				.MsgText "ObjRealIni" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].ObjRealIni,2)") & vbTab, 0
				.MsgText "ImpObjRealIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjRealIni,2)") & vbTab, 0			
				.MsgText "MaqObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MaqObj") & vbNewLine, 0	
				.MsgText "CanModObj" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanMod[4]") & vbTab, 0
				.MsgText "ObjPresMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjPresMod") & vbTab, 0
				.MsgText "ImpObjPresMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjPresMod,2)") & vbTab, 0			
				.MsgText "ObjMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjMod") & vbTab, 0
				.MsgText "ImpObjMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjMod,2)") & vbTab, 0
				.MsgText "ObjRealMod" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].ObjRealMod,2)") & vbTab, 0
				.MsgText "ImpObjRealMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjRealMod,2)") & vbTab, 0			
				.MsgText "MatObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MatObj") & vbNewLine, 0			
				.MsgText "CanPteObj" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanPte[4]") & vbTab, 0
				.MsgText "ObjPresPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjPresPte") & vbTab, 0
				.MsgText "ImpObjPresPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjPresPte,2)") & vbTab, 0			
				.MsgText "ObjPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjPte") & vbTab, 0
				.MsgText "ImpObjPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjPte,2)") & vbTab, 0			
				.MsgText "ObjRealPte" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].ObjRealPte,2)") & vbTab, 0
				.MsgText "ImpObjRealPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjRealPte,2)") & vbTab, 0			
				.MsgText "MdoObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MdoObj") & vbNewLine, 0
				.MsgText "CanObj" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.CanObj,2)") & vbTab, 0
				.MsgText "ObjPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].ObjPres") & vbTab, 0
				.MsgText "ImpObjPres" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjPres,2)") & vbTab, 0			
				.MsgText "Obj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Obj") & vbTab, 0
				.MsgText "ImpObj" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObj,2)") & vbTab, 0			
				.MsgText "ObjReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].ObjReal,2)") & vbTab, 0
				.MsgText "ImpObjReal" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpObjReal,2)") & vbTab, 0			
				.MsgText "OtrObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].OtrObj") & vbNewLine, 0		
				.MsgText String(12, vbTab) & "SubObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].SubObj") & vbNewLine & vbNewLine, 0				
				
				'MEDICIONES DE PLANIFICACIÓN
				.MsgText "PLANIFICADO A LA FECHA" & vbTab & vbTab & "PRODUCCIÓN ESPERADA" & String(4, vbTab) & "COSTE ESTIMADO" & vbNewLine, 1
				
				.MsgText "CanIniPlan" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanIni[5]") & vbTab, 0
				.MsgText "PlanPresIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanPresIni") & String(3, vbTab), 0		
				.MsgText "PlanIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanIni") & vbTab, 0
				.MsgText "ImpPlanIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanIni,2)") & String(5, vbTab), 0			
				.MsgText "MaqPlan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MaqPlan") & vbNewLine, 0		
				.MsgText "CanModPlan" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanMod[5]") & vbTab, 0
				.MsgText "PlanPresMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanPresMod") & String(3, vbTab), 0		
				.MsgText "PlanMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanMod") & vbTab, 0
				.MsgText "ImpPlanMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanMod,2)") & String(5, vbTab), 0			
				.MsgText "MatPlan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MatPlan") & vbNewLine, 0		
				.MsgText "CanPtePlan" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanPte[5]") & vbTab, 0
				.MsgText "PlanPresPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanPresPte") & String(3, vbTab), 0		
				.MsgText "PlanPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanPte") & vbTab, 0
				.MsgText "ImpPlanPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanPte,2)") & String(5, vbTab), 0	
				.MsgText "MdoPlan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].MdoPlan") & vbNewLine, 0			
				.MsgText "CanPlan" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanPlan") & vbTab, 0
				.MsgText "PlanPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanPres") & vbTab, 0
				.MsgText "ImpPlanPres" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanPres,2)") & vbTab, 0			
				.MsgText "Plan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].Plan") & vbTab, 0
				.MsgText "ImpPlan" & vbTab, 1
				.MsgText .GetField ("Relaciones.ImpPlan") & String(5, vbTab), 0			
				.MsgText "OtrPlan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].OtrPlan") & vbNewLine, 0			
				.MsgText "CanPlanAnt" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanPlanAct") & String(5, vbTab), 0
				.MsgText "PlanAnt" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanAnt") & vbTab, 0
				.MsgText "ImpPlanAnt" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanAnt,2)") & String(5, vbTab), 0			
				.MsgText "SubPlan" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].SubPlan") & vbNewLine, 0		
				.MsgText "CanPlanAct" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanPlanAct") & String(5, vbTab), 0
				.MsgText "PlanAct" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].PlanAct") & vbTab, 0
				.MsgText "ImpPlanAct" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpPlanAct,2)") & vbNewLine & vbNewLine, 0				
				
				'MEDICIONES DE PRODUCCIÓN
				.MsgText "CANTIDAD EJECUTADA" & vbTab & vbTab & "PRODUCCIÓN" & vbTab & vbTab & "VALOR GANADO" & vbTab & vbTab & "COSTE REAL" & vbNewLine, 1 
				
				.MsgText "CanIniReal" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanIni[3]") & vbTab, 0
				.MsgText "RealPresIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealPresIni") & vbTab, 0			
				.MsgText "RealObjIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealObjIni") & vbTab, 0
				.MsgText "RealIni" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].RealIni,2)") & vbTab, 0
				.MsgText "ImpRealIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealIni,2)") & String(5, vbTab), 0		
				.MsgText "MaqReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].MaqReal,2)") & vbNewLine, 0				
				.MsgText "CanModReal" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanMod[3]") & vbTab, 0
				.MsgText "RealPresMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealPresMod") & vbTab, 0		
				.MsgText "RealObjMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealObjMod") & vbTab, 0			
				.MsgText "RealMod" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].RealMod,2)") & vbTab, 0
				.MsgText "ImpRealMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealMod,2)") & String(5, vbTab), 0			
				.MsgText "MatReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].MatReal,2)") & vbNewLine, 0			
				.MsgText "CanPteReal" & vbTab, 1
				.MsgText .EvalNum ("Relaciones.CanPte[3]") & vbTab, 0
				.MsgText "RealPresPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealPresPte") & vbTab, 0		
				.MsgText "RealObjPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealObjPte") & vbTab, 0		
				.MsgText "RealPte" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].RealPte,2)") & vbTab, 0
				.MsgText "ImpRealPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealPte,2)") & String(5, vbTab), 0			
				.MsgText "MdoReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].MdoReal,2)") & vbNewLine, 0			
				.MsgText "CanReal" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanReal") & vbTab, 0
				.MsgText "RealPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealPres") & vbTab, 0
				.MsgText "ImpRealPres" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealPres,2)") & vbTab, 0			
				.MsgText "RealObj" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealObj") & vbTab, 0
				.MsgText "ImpRealObj" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealObj,2)") & vbTab, 0			
				.MsgText "Real" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].Real,2)") & vbTab, 0
				.MsgText "ImpReal" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpReal,2)") & vbTab, 0			
				.MsgText "OtrReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].OtrReal,2)") & vbNewLine, 0				
				.MsgText "CanRealAnt" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealAct") & String(3, vbTab), 0
				.MsgText "EvmCpi" & vbTab, 1
				'Si EvmCpi es menor que 1, se muestra en rojo
				If  .GetField ("Relaciones.EvmCpi") < 1 Then
					color = 2
				Else
					color = 0
				End If
				.MsgText .EvalNum ("round(Relaciones.EvmCpi,4)") & vbTab, color
				.MsgText "RealAnt" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].RealAnt,2)") & vbTab, 0
				.MsgText "ImpRealAnt" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealAnt,2)") & String(5, vbTab), 0			
				.MsgText "SubReal" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].SubReal,2)") & vbNewLine, 0			
				.MsgText "CanRealAct" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealAct") & String(3, vbTab), 0
				.MsgText "EvmSpi" & vbTab, 1
				'Si EvmSpi es menor que 1, se muestra en rojo
				If  .GetField ("Relaciones.EvmSpi") < 1 Then
					color = 2
				Else
					color = 0
				End If
				.MsgText .EvalNum ("round(Relaciones.EvmSpi,4)") & vbTab, color
				.MsgText "RealAct" & vbTab, 1
				.MsgText .EvalNum ("round(Conceptos[Código==Relaciones.CodInf].RealAct,2)") & vbTab, 0
				.MsgText "ImpRealAct" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealAct,2)") & vbNewLine & vbNewLine, 0

				.MsgText "DESGLOSE DE LA PRODUCCIÓN" & vbNewLine, 1
				
				.MsgText "CanRealNoCertIni" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealNoCertIni") & vbTab, 0
				.MsgText "RealNoCertPresIni" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealNoCertPresIni") & vbTab, 0
				.MsgText "ImpRealNoCertPresIni" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealNoCertPresIni,2)") & vbNewLine, 0			
				.MsgText "CanRealNoCertMod" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealNoCertMod") & vbTab, 0
				.MsgText "RealNoCertPresMod" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealNoCertPresMod") & vbTab, 0
				.MsgText "ImpRealNoCertPresMod" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealNoCertPresMod,2)") & vbNewLine, 0			
				.MsgText "CanRealNoCertPte" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealNoCertPte") & vbTab, 0
				.MsgText "RealNoCertPresPte" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealNoCertPresPte") & vbTab, 0
				.MsgText "ImpRealNoCertPresPte" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealNoCertPresPte,2)") & vbNewLine, 0			
				.MsgText "CanRealNoCert" & vbTab, 1
				.MsgText .GetField ("Relaciones.CanRealNoCert") & vbTab, 0
				.MsgText "RealNoCertPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealNoCertPres") & vbTab, 0
				.MsgText "ImpRealNoCertPres" & vbTab, 1
				.MsgText .EvalNum ("round(Relaciones.ImpRealNoCertPres,2)") & vbNewLine, 0			
				.MsgText "RealCertPres" & vbTab, 1
				.MsgText .EvalNum ("Conceptos[Código==Relaciones.CodInf].RealCertPres") & vbNewLine, 0				
			End If
		End If
	End With
End If


'FUNCIONES
Function CheckMarcado (Check)
	If Check = 1 Then
		CheckMarcado = "Sí"
	Else
		CheckMarcado = "No"
	End If
End Function

Function FormateaFecha (Fec)  ' Añade 29220 días, entre 1900 y 1980, y añade el formato de D/M/YYYY si tiene valor en fecha
	If Fec > 0 Then
		Fecha1 = DateAdd("d", 29220, Fec)
		Fec1 = Day(Fecha1) & "-" & Month(Fecha1) & "-" & Year(Fecha1)
		FormateaFecha = Fec1
	Else
		FormateaFecha = ""
	End If
End Function

