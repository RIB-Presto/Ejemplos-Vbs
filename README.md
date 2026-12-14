# Ejemplos de complementos VBScript para Presto

Colección de utilidades en **VBScript (VBS)** para **Presto** destinadas a automatizar tareas habituales, mejorar la consistencia de los datos y facilitar procesos de exportación y generación de informes.

Cada script es independiente: se puede usar tal cual o como base para crear complementos propios. Si buscas un ejemplo más sencillo y comentado para empezar, consulta [Ejemplo-de-complemento-para-adaptar-a-otros-usos](https://github.com/RIB-Presto/Ejemplo-de-complemento-para-adaptar-a-otros-usos).

---

# Resumen

| Script | Qué hace | ¿Modifica la obra? | Requisitos adicionales |
| ------ | -------- | ------------------ | ---------------------- |
| [Asigna color a capítulos en proporción al importe](Asigna%20color%20a%20cap%C3%ADtulos%20en%20proporci%C3%B3n%20al%20importe.vbs) | Colorea los capítulos según su peso económico | Sí (Color) | – |
| [Calcula las fechas reales en función del avance de la obra](Calcula%20las%20fechas%20reales%20en%20funci%C3%B3n%20del%20avance%20de%20la%20obra.vbs) | Calcula fechas reales de inicio y fin según el avance | Sí (fechas reales) | Planificación con actividades calculadas |
| [Corrige el campo Unidad](Corrige%20el%20campo%20Unidad.VBS) | Unifica la escritura de las unidades de medida | Sí (Ud) | – |
| [Crea resúmenes con las diferencias entre varios que empiezan igual](Crea%20res%C3%BAmenes%20con%20las%20diferencias%20entre%20varios%20que%20empiezan%20igual.vbs) | Genera resúmenes cortos a partir de textos parecidos | Opcional (Resumen) | Seleccionar 2 o más conceptos |
| [Detecta textos con caracteres no imprimibles](Detecta%20textos%20con%20caracteres%20no%20imprimibles.vbs) | Localiza textos con caracteres problemáticos | Sí (marca Tag) | – |
| [Exporta a One Click LCA](Exporta%20a%20One%20Click%20LCA.vbs) | Genera los materiales en formato One Click LCA | No | Clase LCA en Código2 |
| [Exporta árbol o conceptos a Excel](Exporta%20%C3%A1rbol%20o%20conceptos%20a%20Excel.vbs) | Vuelca el árbol o la lista de conceptos a Excel | No | Microsoft Excel |
| [Exporta datos de un concepto](Exporta%20datos%20de%20un%20concepto.VBS) | Lista todos los datos de un concepto | No | Presto 24 o superior; seleccionar un concepto |
| [Exporta facturas](Exporta%20facturas.vbs) | Exporta facturas, suministros, vencimientos y entidades | Sí (marca Exp) | Presto 24 o superior |
| [Genera una lista de informes en PDF](Genera%20una%20lista%20de%20informes%20en%20PDF.vbs) | Genera varios informes en PDF de una vez | No | Ajustar rutas en el script |
| [Lista abreviaturas del resumen](Lista%20abreviaturas%20del%20resumen.vbs) | Lista las abreviaturas usadas en los resúmenes | No | – |
| [Recodifica capítulos y partidas con el código decimal](Recodifica%20cap%C3%ADtulos%20y%20partidas%20con%20el%20c%C3%B3digo%20decimal.vbs) | Crea códigos tipo `02.12.45` a partir del EDT | Opcional (Código o Código2) | – |

Los scripts que modifican la obra activan el mecanismo de **Deshacer** de Presto, por lo que los cambios pueden revertirse.

---

# Scripts incluidos

## 1. [Asigna color a capítulos en proporción al importe](Asigna%20color%20a%20cap%C3%ADtulos%20en%20proporci%C3%B3n%20al%20importe.vbs)

Asigna colores a los capítulos del primer nivel en función de su peso económico dentro del presupuesto: cuanto mayor es el importe, más intenso es el color.
Se elige un color base (rojo, naranja, verde, azul…) y no se altera el color de los capítulos con importe nulo. Útil para el análisis visual de la distribución de costes.

## 2. [Calcula las fechas reales en función del avance de la obra](Calcula%20las%20fechas%20reales%20en%20funci%C3%B3n%20del%20avance%20de%20la%20obra.vbs)

Calcula las fechas reales de inicio y fin de las actividades calculadas (partidas y tareas) según su avance. Permite elegir cómo se mide el avance:

1. Certificación respecto a presupuesto
2. Certificación respecto a objetivo
3. Producción respecto a objetivo
4. Avance introducido por el usuario en `PorAvance`

Si ya existe una fecha real de inicio, se mantiene.

## 3. [Corrige el campo Unidad](Corrige%20el%20campo%20Unidad.VBS)

Unifica la escritura de las unidades de medida (`ml` → `m`, `m²` → `m2`, `tm` → `t`, `kwh` → `kWh`…), sin distinguir mayúsculas y minúsculas, y elimina puntos y espacios.
La tabla de equivalencias está al principio del script y se puede ampliar. Si la obra está en solo lectura, muestra los cambios sin aplicarlos.

## 4. [Crea resúmenes con las diferencias entre varios que empiezan igual](Crea%20res%C3%BAmenes%20con%20las%20diferencias%20entre%20varios%20que%20empiezan%20igual.vbs)

A partir de varios conceptos seleccionados cuyos textos empiezan igual, genera resúmenes que conservan el principio común y añaden solo lo que los diferencia. Por ejemplo:

```
Pilar conformado con perfil tubular cuadrado, tipo S355 J2H 250x12 mm
Pilar conformado con perfil tubular circular, tipo S355 J2H 273x12 mm
```

se convierten en:

```
Pilar cuadrado, tipo S355 J2H RHS 250x12 mm
Pilar circular, tipo S355 J2H CHS 273x12 mm
```

Se puede elegir partir del resumen o del texto, el número de palabras iniciales que se mantienen y si el resultado se muestra como mensaje o sustituye al resumen. Se aplica una vez por cada grupo de conceptos parecidos.

## 5. [Detecta textos con caracteres no imprimibles](Detecta%20textos%20con%20caracteres%20no%20imprimibles.vbs)

Localiza los textos que contienen caracteres no imprimibles, además de `\` y `{`, que pueden causar problemas de visualización o exportación. Marca los conceptos afectados en el campo `Tag` y muestra un fragmento del texto donde aparece el problema.
Facilita la limpieza de datos importados.

## 6. [Exporta a One Click LCA](Exporta%20a%20One%20Click%20LCA.vbs)

Genera un listado CSV de materiales en el formato que necesita **One Click LCA** para el análisis de ciclo de vida.
Solo se incluyen los materiales (naturaleza 8) con cantidad y cuyo campo `Código2` contenga una clase de One Click LCA (`BEAM`, `COLUMN`, `SLAB`, `ROOF`…). Por eso, antes de ejecutarlo hay que asignar la clase en `Código2`.
El resultado aparece en la ventana **Mensajes**, desde donde se puede guardar como archivo.

## 7. [Exporta árbol o conceptos a Excel](Exporta%20%C3%A1rbol%20o%20conceptos%20a%20Excel.vbs)

Exporta a una hoja de Excel nueva el árbol del presupuesto o la lista de conceptos, con los campos principales (naturaleza, código, resumen, unidad, cantidad, precio…).
Los campos exportados se definen al principio del script y se pueden modificar. Requiere tener **Microsoft Excel** instalado.

## 8. [Exporta datos de un concepto](Exporta%20datos%20de%20un%20concepto.VBS)

Muestra en la ventana **Mensajes** todos los datos del concepto seleccionado: identificación, datos BIM, precios, cantidades y relaciones. Desde allí se pueden exportar a un archivo externo.
Útil para auditorías, documentación externa o revisiones técnicas. Requiere **Presto 24** o superior.

## 9. [Exporta facturas](Exporta%20facturas.vbs)

Genera en la ventana **Mensajes** las facturas de la obra desde una fecha, con sus suministros, vencimientos, entidades y variables, en un formato tabulado que se puede guardar como archivo o copiar a Excel. Opcionalmente incluye los campos para **Winconta** (variable `Winconta` al principio del script).
Las facturas exportadas se marcan en el campo `Exp` y no vuelven a exportarse en ejecuciones posteriores. Requiere **Presto 24** o superior.

## 10. [Genera una lista de informes en PDF](Genera%20una%20lista%20de%20informes%20en%20PDF.vbs)

Genera en PDF, de una sola vez, una lista de informes definida en el propio script, usando las respuestas por defecto de cada informe.
Antes de usarlo hay que revisar al principio del script:

* `RutaInformes`: carpeta de informes de Presto. Por defecto `C:\Users\Public\Presto\26.00\Reports\`; cambiar `26.00` por la versión instalada.
* `RutaDestino`: carpeta donde se guardan los PDF. Por defecto `C:\Temp\`.
* `listaInformes`: informes que se generan.

## 11. [Lista abreviaturas del resumen](Lista%20abreviaturas%20del%20resumen.vbs)

Muestra las abreviaturas usadas en los resúmenes de las partidas (palabras que terminan en punto y no contienen cifras), opcionalmente ordenadas por longitud y filtradas por una máscara de códigos.
Ayuda a estandarizar la terminología y mejorar la lectura.

## 12. [Recodifica capítulos y partidas con el código decimal](Recodifica%20cap%C3%ADtulos%20y%20partidas%20con%20el%20c%C3%B3digo%20decimal.vbs)

Crea códigos de la forma `002.012.045` a partir del código EDT de capítulos y partidas. Permite:

* `0`: mostrar los códigos generados como mensajes, sin cambiar nada
* `1`: sustituir los códigos
* `2`: guardar el nuevo código en `Código2`

El carácter de relleno, la longitud de cada nivel y el separador se configuran al principio del script.

---

# Requisitos

* Presto (versión compatible con automatización mediante VBScript; algunos scripts requieren Presto 24 o superior, ver tabla)
* Entorno Windows con VBScript habilitado
* Permisos adecuados para leer y escribir datos de la obra y exportar archivos

---

# Uso

1. Descargar el script deseado (botón **Download raw file** en GitHub).
2. Abrir la obra en Presto.
3. Ejecutar el script desde los complementos de Presto.
4. Seguir las instrucciones o mensajes que muestre el script.
5. Revisar los resultados generados (ventana Mensajes, Excel, PDF o modificaciones en la obra).

> **Recomendación:** se recomienda probar primero los scripts que modifican datos en una copia de la obra.

---

# Adaptar los scripts

* Todos acceden a la obra activa con `Set po = GetObject("", "Presto.App.18")` y recorren tablas con `SetElement` / `GetElement`.
* Los valores configurables (colores, unidades, rutas, campos…) están al principio de cada script.
* Los archivos están codificados en **Windows-1252**, que es la codificación que espera VBScript. Para editarlos, usa un editor que respete esa codificación (Notepad++, VS Code con *Reopen with Encoding*). No los edites desde el editor web de GitHub ni los guardes en UTF-8, o los textos y los nombres de campo con tilde (`Código`, `Categoría`…) dejarán de funcionar.

---

# Licencia

Publicado bajo **The Unlicense** (dominio público).
Puedes adaptarlo y reutilizarlo según tus necesidades.
