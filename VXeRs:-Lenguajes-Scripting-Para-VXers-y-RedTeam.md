
![JennyLab Logo](https://github.com/JennyLab/JennyWiki/blob/main/jennylogo.png?raw=1)



<details>
  <summary>Indice</summary>

<!-- TOC start -->

- [1. Introducción](#3-introducción)
   * [1.1. ¿Qué es VBA?](#31-qué-es-vba)
   * [1.2. ¿Qué es VBScript?](#32-qué-es-vbscript)
   * [1.3. Objetivos del documento](#33-objetivos-del-documento)
   * [1.4. Estructura del documento](#34-estructura-del-documento)
   * [1.5. Audiencia](#35-audiencia)
   * [1.6. Requisitos previos](#36-requisitos-previos)
- [2. VBA](#2-vba)
   * [2.2. Uso de VBA cómo lenguaje script para documentos](#22-uso-de-vba-cómo-lenguaje-script-para-documentos)
      + [2.1.1. Explicación del código:](#211-explicación-del-código)
      + [2.1.2. Búsqueda de {{ foto }}](#312-búsqueda-de-foto-)
      + [2.1.3. Consideraciones](#313-consideraciones)
   * [2.3. Ejemplo básico para antender el Lenguaje](#314-ejemplo-básico-para-antender-el-lenguaje)
   * [2.4. Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`](#316-ejemplo-de-código-vba-para-llamar-a-getprocaddress-y-loadlibrary)
   * [2.5. Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`](#317-ejemplo-de-código-vba-para-llamar-a-getprocaddress-y-loadlibrary)
   * [2.6. Lamadas a la GDI](#25-lamadas-a-la-gdi)
   * [2.7. Llamada a ntdll.dll](#319-llamada-a-ntdlldll)
   * [2.8. Ejecutar JavaScript desde VBA](#3110-ejecutar-javascript-desde-vba)
      + [2.8.1 Ejecución de PowerShell desde VBA](#3111-ejecución-de-powershell-desde-vba)
   * [2.9. Ejecutar Batch desde VBA](#3112-ejecutar-batch-desde-vba)
   * [2.10. Ejecutar VBScript desde VBA](#3113-ejecutar-vbscript-desde-vba)
      + [2.10.1. Ejecutar VBScript desde VBA: Cargando .vbs](#3114-ejecutar-vbscript-desde-vba-cargando-vbs)
      + [2.10.2 Ejecutar VBScript desde VBA: Código embebido](#3115-ejecutar-vbscript-desde-vba-código-embebido)
   * [2.11. Inyección: VBA en Documento Word abierto](#3116-inyección-vba-en-documento-word-abierto)
      + [2.11.1 Resumen](#3117-resumen)
- [3. VBS / VBScript / Visual Basic Script](#4-vbs-vbscript-visual-basic-script)
   * [3.1. Inyectando texto e imagen en un documento abierto](#48-inyectando-texto-e-imagen-en-un-documento-abierto)
      + [3.1.1. Explicación del código](#281-explicación-del-código)
      + [3.1.2. Consideraciones](#282-consideraciones)

<!-- TOC end -->

<!-- TOC --><a name="3-introducción"></a>

</details>


# 1. Introducción
<p style="text-align: justify;">
En este documento, exploraremos cómo utilizar VBA (Visual Basic for Applications) y VBScript para automatizar tareas y manipular documentos de Word. Estos lenguajes de scripting son herramientas poderosas para desarrolladores y profesionales de TI que buscan automatizar procesos repetitivos y mejorar la eficiencia en el manejo de documentos.
</p>
<!-- TOC --><a name="31-qué-es-vba"></a>
## 1.1. ¿Qué es VBA?
<p style="text-align: justify;">
VBA es un lenguaje de programación que se utiliza para automatizar tareas en aplicaciones de Microsoft Office, como Word, Excel y Access. Permite a los usuarios escribir scripts y macros para realizar tareas complejas de manera rápida y eficiente.
</p>

<!-- TOC --><a name="32-qué-es-vbscript"></a>
## 1.2. ¿Qué es VBScript?
<p style="text-align: justify;">
VBScript es una versión ligera de Visual Basic diseñada específicamente para la creación de scripts que facilitan la automatización de tareas en sistemas Windows. Se caracteriza por ser más simple y menos potente que VBA (Visual Basic for Applications), pero resulta muy útil para implementar scripts orientados a tareas sencillas o medianamente complejas en entornos donde no es necesario un control avanzado o herramientas más robustas. VBScript se utiliza ampliamente en el ámbito de la administración del sistema, ya que permite interactuar directamente con el sistema operativo y con aplicaciones mediante WSH (Windows Script Host), un entorno de ejecución que habilita la ejecución de scripts con extensiones como .vbs o .js. Además, VBScript tiene capacidad para realizar tareas como la gestión de archivos, la automatización de configuraciones del sistema, y el control básico de aplicaciones. A pesar de su utilidad, VBScript ha caído en desuso en los últimos años debido al creciente énfasis en tecnologías más modernas y seguras, y por restricciones de Microsoft para mitigar vulnerabilidades, ya que en el pasado VBScript fue un vector frecuente para la distribución de malware debido a su capacidad para ejecutarse en sistemas sin muchas restricciones y su fácil integración con navegadores como Internet Explorer. Sin embargo, en ciertos entornos heredados, VBScript todavía encuentra aplicaciones prácticas para la automatización rápida y scripts de mantenimiento ligero.

ℹ️ **NOTA:** Un detalle importante que añadir en cuanto a la audiencia procedente de profesionales RedTeam o pequeños kiddies con inteciones finales de serlo. En el mundo real, cuando te enfrentas a sistemas de seguridad cada día más y más avanzados. Tener en tu arsenal herramientas y payloads en estos lenguajes puede determinar el éxito o el fracáso de un ataque avanazado contra una infaestructura.

ℹ️ **NOTA:** Se presupone en todo momento el hecho de que la audiencia con procedencia RedTeam cuenta con un arsena y su finalidad es el de mejorarlo, si no es así... Puede ser un momento ideal para empezarla y obtener tus primeros consejos en cuanto a payloads y metodologías de ataque. Más adelante se añadirán secciones a este docmento con ideas y técnicas de desarrollo de frameworks y de ataque, también el uso de algunas frameworks de desarrollo ( aunque no podría decir "onpromise" porque mi tendencía personal es la de escribirlo yo. También existe un odio personal hacia todo lo que está programado yo, y estos motivos suelen alejarme de esos inmundos... Yo ya fuí kiddie #script_kiddies en Arrakis ;)
</p>

<!-- TOC --><a name="33-objetivos-del-documento"></a>
## 1.3. Objetivos del documento

* Dominar el uso de VBA para la manipulación avanzada de documentos de Word.
* Analizar ejemplos prácticos que integren VBA y VBScript para resolver tareas específicas.
* Comprender cómo interactuar con otros lenguajes de scripting desde VBA.
* Aplicar las mejores prácticas y considerar aspectos clave al trabajar con VBA y VBScript.

<!-- TOC --><a name="34-estructura-del-documento"></a>
## 1.4. Estructura del documento
El documento se organiza en secciones que abordan diversos aspectos del uso de VBA y VBScript. Cada sección proporciona ejemplos de código acompañados de explicaciones claras y detalladas, diseñadas para facilitar la comprensión y la aplicación práctica de los conceptos por parte del lector.

<!-- TOC --><a name="35-audiencia"></a>
## 1.5. Audiencia
<p style="text-align: justify;">
La audiencia principal de este documento son los expertos en RedTeam, desarrolladores, profesionales de TI y entusiastas de la tecnología interesados en aprender a utilizar VBA y VBScript para automatizar tareas y manipular documentos de Word. No se requiere experiencia previa en programación, pero si es recomiendable tener previamente. Conocimientos básicos de scripting y programación. 
</p> 

<!-- TOC --><a name="36-requisitos-previos"></a>
## 1.6. Requisitos previos
Es necesario contar con un entorno de desarrollo compatible con VBA y VBScript, como Microsoft Office o un editor de texto que soporte scripts de Windows. También es necesario disponer de un sistema Windows operativo para ejecutar y probar los scripts.


<!-- TOC --><a name="2-vba"></a>
# 2. VBA
<p style="text-align: justify;">
VBA o Visual Basic for Applications es un lenguaje de programación desarrollado por Microsoft, ampliamente utilizado para la automatización de tareas dentro del ecosistema de aplicaciones de Microsoft Office. Diseñado para integrarse de manera nativa con programas como Word, Excel, PowerPoint y Outlook, VBA permite a los usuarios extender las capacidades de estas herramientas mediante scripts personalizados que interactúan con sus objetos, métodos y propiedades. Su utilidad no solo se limita a la automatización administrativa, sino que también se destaca en evaluaciones de seguridad y pruebas de penetración gracias a su flexibilidad y acceso profundo a las funciones del sistema.

VBA permite interactuar con objetos COM (Component Object Model) y con el sistema operativo de Windows, facilitando tareas como la manipulación de documentos de Word y hojas de cálculo en Excel, el envío automatizado de correos electrónicos desde Outlook, y la creación de presentaciones en PowerPoint. Además, ofrece capacidades avanzadas para interactuar con APIs del sistema operativo, realizar consultas WMI (Windows Management Instrumentation) y ejecutar funciones de bibliotecas DLL externas, lo que lo convierte en una herramienta poderosa para evaluaciones de seguridad en entornos corporativos.

Un ejemplo típico de su uso es la creación de macros en Excel para procesar grandes volúmenes de datos de forma automatizada. Sin embargo, al igual que con VBScript, esta capacidad ha sido explotada por actores malintencionados para insertar código que ejecuta acciones maliciosas, como la descarga de payloads o el acceso a datos sensibles. Debido a esto, el conocimiento de VBA no solo es valioso para la automatización de tareas legítimas, sino también para identificar y mitigar posibles vectores de ataque en el contexto de la seguridad informática.

A pesar de los riesgos, VBA sigue siendo una herramienta relevante en entornos empresariales, especialmente en sistemas heredados donde la automatización personalizada sigue siendo crítica. Su capacidad para trabajar con bibliotecas externas y ejecutar código dinámico lo hace atractivo para simulaciones avanzadas de actividades maliciosas en escenarios de Red Team y Pentesting.

Algunos conceptos fundamentales de VBA incluyen el uso de variables explícitas mediante **Dim**, el manejo de bucles **(For, While)** y estructuras condicionales **(If...Then...Else)**, así como la manipulación avanzada de objetos y eventos. Además, VBA permite realizar llamadas a funciones de bibliotecas externas mediante declaraciones como **Declare** y **PtrSafe**. Esto lo convierte en una herramienta indispensable para administradores de sistemas, analistas de seguridad y equipos de Red Team que necesitan automatizar procesos, evaluar configuraciones de seguridad y simular ataques en entornos Windows.
</p>

<!-- TOC --><a name="22-uso-de-vba-cómo-lenguaje-script-para-documentos"></a>
## 2.1. Uso de VBA cómo lenguaje script para documentos
Vamos hacer una instrumentación común cómo la que se haría en un documento Word. Para hacer esto en VBA, puedes recorrer el contenido del documento de Word, buscando las cadenas {{ foto }} y {{ texto1 }}, y reemplazarlas por una imagen y un texto respectivamente. 

Aquí un ejemplo que puede ayudarte a entender mejor cómo hacerlo.

```vb
Sub InsertarContenido()
    Dim doc As Document
    Dim rango As Range
    Dim imagenPath As String
    Dim texto As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\Users\Public\\Documents\jennylogo.jpg"

    ' Texto a insertar
    texto = "JennyL4b Is Sexy!"

    ' Buscar y reemplazar {{ foto }} por la imagen
    Set rango = doc.Content
    With rango.Find
        .ClearFormatting
        .Text = "{{ foto }}"
        If .Execute Then
            ' Insertar la imagen en el lugar donde se encontro {{ foto }}
            rango.InlineShapes.AddPicture FileName:=imagenPath
        End If
    End With

    ' Buscar y reemplazar {{ texto1 }} por el texto deseado
    Set rango = doc.Content
    With rango.Find
        .ClearFormatting
        .Text = "{{ texto1 }}"
        If .Execute Then
            ' Reemplazar {{ texto1 }} por el texto
            rango.Text = texto
        End If
    End With
End Sub
```


<!-- TOC --><a name="211-explicación-del-código"></a>
### 2.1.1. Explicación del código:
**Definición** | de variables:
**doc**  *se refiere al documento activo.*
**rango** es la parte del documento donde se busca y reemplaza el texto.
**imagenPath** contiene la ruta de la imagen que quieres insertar.
**texto** es el texto que reemplazará la cadena {{ texto1 }}.


<!-- TOC --><a name="312-búsqueda-de-foto-"></a>
### 2.1.2. Búsqueda de {{ foto }}
* Utiliza el objeto Find para buscar la cadena {{ foto }}.
* Cuando se encuentra: La imagen especificada en imagenPath se inserta en esa posición.

### 2.2.3. Búsqueda de {{ texto1 }}
* De forma similar, busca {{ texto1 }} y lo reemplaza con el texto especificado en la variable texto.

<!-- TOC --><a name="313-consideraciones"></a>
### 2.1.4. Consideraciones
ℹ️ **NOTA:** Asegúrate de que el documento de Word esté abierto antes de ejecutar el código.
La ruta de la imagen debe ser válida y accesible desde el código VBA.
Este código asume que solo hay una aparición de {{ foto }} y {{ texto1 }}. Si hay varias, el código puede necesitar ajustes para iterar por todas las instancias.


<!-- TOC --><a name="314-ejemplo-básico-para-antender-el-lenguaje"></a>
### 2.1.5. Ejemplo básico para antender el Lenguaje
```vb
Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Sub PausarEjecucion()
    MsgBox "La ejecución se pausará durante 5 segundos"
    Sleep 5000 ' Pausa la ejecución por 5000 milisegundos (5 segundos)
    MsgBox "La ejecución ha reanudado"
End Sub
```


<!-- TOC --><a name="316-ejemplo-de-código-vba-para-llamar-a-getprocaddress-y-loadlibrary"></a>
### 2.1.6. Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`
Este ejemplo usa la función `GetProcAddress` para obtener la dirección de una función dentro de una DLL cargada. Usaremos la DLL `kernel32.dll` como ejemplo.


```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Declare PtrSafe Function MessageBox Lib "user32.dll" Alias "MessageBoxA" (ByVal hwnd As Long, ByVal lpText As String, ByVal lpCaption As String, ByVal uType As Long) As LongSub CargarDLLyObtenerFuncion()
    Dim hModule As Long
    Dim pFunc As Long
    Dim resultado As Long    ' Cargar la DLL
    hModule = LoadLibrary("kernel32.dll")    If hModule = 0 Then
        MsgBox "Error al cargar la DLL."
        Exit Sub
    End If    ' Obtener la dirección de la función GetTickCount
    pFunc = GetProcAddress(hModule, "GetTickCount")    If pFunc = 0 Then
        MsgBox "Error al obtener la dirección de la función."
        Exit Sub
    End If    ' Llamar a la funcion GetTickCount (usando la dirección de la función)
    resultado = CallFunction(pFunc)    ' Mostrar el resultado (el número de milisegundos desde que el sistema arrancó)
    MsgBox "Resultado de GetTickCount: " & resultado
End SubFunction CallFunction(ByVal pFunc As Long) As Long
    ' Esta función usa la dirección de la función obtenida
    ' Llamada indirecta a la función GetTickCount
    ' Esto sería una simplificación; en un entorno real, se usarían mecanismos como "CallWindowProc" o APIs adicionales para invocar dinámicamente las funciones
    CallFunction = pFunc ' Simulación, solo para ilustrar el uso
End Function
```


<!-- TOC --><a name="317-ejemplo-de-código-vba-para-llamar-a-getprocaddress-y-loadlibrary"></a>
### 2.1.7. Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`

Este ejemplo usa la función `GetProcAddress` para obtener la dirección de una función dentro de una DLL cargada. Usaremos la DLL `kernel32.dll` como ejemplo.

```vb
pFunc = GetProcAddress(hModule, "GetTickCount")
hModule = GetModuleHandle("kernel32.dll")
```


<!-- TOC --><a name="25-lamadas-a-la-gdi"></a>
### 2.1.8. Lamadas a la GDI

```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function CreatePen Lib "gdi32.dll" (ByVal fnPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long

Sub CrearLapis()
    Dim hModule As Long
    Dim pCreatePen As Long
    Dim hPen As Long
    
    ' Cargar la librería gdi32.dll
    hModule = LoadLibrary("gdi32.dll")
    
    ' Obtener la dirección de la función CreatePen
    pCreatePen = GetProcAddress(hModule, "CreatePen")
    
    If pCreatePen <> 0 Then
        ' Crear un lápiz (solo como ejemplo, no dibuja en VBA directamente)
        hPen = CreatePen(0, 2, RGB(255, 0, 0)) ' Estilo sólido, grosor 2, color rojo
        MsgBox "Lápiz creado con éxito: " & hPen
    Else
        MsgBox "No se pudo cargar la función CreatePen."
    End If
End Sub
```


<!-- TOC --><a name="319-llamada-a-ntdlldll"></a>
### 2.1.9. Llamada a ntdll.dll
Para ilustrar el acceso a funciones avanzadas del sistema, en esta sección se presenta un ejemplo práctico que utiliza VBA para llamar a la biblioteca ntdll.dll. Este ejemplo demuestra cómo cargar dinámicamente bibliotecas del sistema y llamar a funciones específicas, como NtQuerySystemInformation, que proporciona información detallada sobre el estado del sistema operativo.

***NOTA IMPORTANTE:*** ESTO HAY PROTECCIONES QUE LO LIMITAN, ESTO SE DA EN UN CONTEXTO CONCRETO QUE POSIBLE LA EJECUCIÓN DE ESTOS PASOS, CÓMO VEREMOS MÁS ADELANTE SE HABLARÁ DEL

```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function NtQuerySystemInformation Lib "ntdll.dll" (ByVal SystemInformationClass As Long, ByVal SystemInformation As Long, ByVal SystemInformationLength As Long, ByRef ReturnLength As Long) As Long

Sub ConsultarInformacionDelSistema()
    Dim hModule As Long
    Dim pNtQuerySystemInformation As Long
    Dim result As Long
    Dim buffer As Long
    Dim length As Long
    
    ' Cargar la libreria ntdll.dll
    hModule = LoadLibrary("ntdll.dll")
    
    ' Obtener la direccion de la función NtQuerySystemInformation
    pNtQuerySystemInformation = GetProcAddress(hModule, "NtQuerySystemInformation")
    
    If pNtQuerySystemInformation <> 0 Then
        ' Llamar a NtQuerySystemInformation para obtener informacion del sistema
        result = NtQuerySystemInformation(0, buffer, 0, length)
        
        ' Mostrar el resultado (solo un ejemplo simple, puedes usar estructuras mas complejas)
        MsgBox "Resultado de NtQuerySystemInformation: " & result
    Else
        MsgBox "No se pudo cargar la función NtQuerySystemInformation."
    End If
End Sub
```


<!-- TOC --><a name="3110-ejecutar-javascript-desde-vba"></a>
### 2.1.9. Ejecutar JavaScript desde VBA
Para ejecutar JavaScript desde VBA, puedes utilizar el motor de JavaScript de Internet Explorer (en versiones más antiguas de Windows) a través de CreateObject("MSHTML.HTMLDocument"). Aquí tienes un ejemplo de cómo podrías ejecutar JavaScript en un objeto de navegador:

Esta técnica es más comúnmente usada cuando necesitas interactuar con un navegador web o manipular el DOM de una página.

```vb
Dim IE As Object
Set IE = CreateObject("InternetExplorer.Application")
IE.Visible = False
IE.Navigate "about:blank"

' Ejecuta JavaScript
IE.document.parentWindow.execScript "alert('Hola desde VBA!')", "JavaScript"
```


<!-- TOC --><a name="3111-ejecución-de-powershell-desde-vba"></a>
#### 2.1.10 Ejecución de PowerShell desde VBA
Para ejecutar PowerShell desde VBA, puedes usar WScript.Shell para ejecutar un script de 
PowerShell.

Este código ejecuta un comando de PowerShell directamente desde VBA. Puedes usar esto para ejecutar scripts de PowerShell o comandos de consola en un entorno de VBA.

```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "powershell -Command ""Write-Host 'Hello from PowerShell'"""
Set objShell = Nothing
```


<!-- TOC --><a name="3112-ejecutar-batch-desde-vba"></a>
### 2.1.11 Ejecutar Batch desde VBA
También puedes ejecutar scripts de Batch desde VBA de manera similar a cómo lo harías con PowerShell, utilizando (WScript.Shell).

* Aquí, el comando cmd.exe /C ejecuta un script de Batch (o simplemente un comando de consola)


```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "cmd.exe /C echo Hello from Batch"
Set objShell = Nothing
```


<!-- TOC --><a name="3113-ejecutar-vbscript-desde-vba"></a>
### 2.1.12 Ejecutar VBScript desde VBA
VBA y VBScript son lenguajes muy similares, y puedes invocar directamente VBScript desde VBA utilizando CreateObject("WScript.Shell") para ejecutar un archivo .vbs o directamente el código VBScript


<!-- TOC --><a name="3114-ejecutar-vbscript-desde-vba-cargando-vbs"></a>
#### 2.1.12. Ejecutar VBScript desde VBA: Cargando .vbs
Este código ejecuta un archivo .vbs desde VBA. Puedes usar esto para ejecutar scripts de VBScript almacenados en archivos .vbs. 

```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "wscript.exe ""C:\ruta\al\script.vbs"""
Set objShell = Nothing
```

<!-- TOC --><a name="3115-ejecutar-vbscript-desde-vba-código-embebido"></a>
### 2.1.13 Ejecutar VBScript desde VBA: Código embebido
Este código incrusta código VBScript directamente en VBA y lo ejecuta. Puedes usar esto para ejecutar scripts de VBScript sin necesidad de archivos externos. 

```vb
Dim vbScript As String
vbScript = "Set objShell = CreateObject(""WScript.Shell"")" & vbCrLf & _
           "objShell.Popup ""Hello from VBScript!""" & vbCrLf & _
           "Set objShell = Nothing"
CreateObject("WScript.Shell").Run "wscript.exe """ & vbScript & """", 0, True
```


<!-- TOC --><a name="3116-inyección-vba-en-documento-word-abierto"></a>
### 2.1.14 Inyección: VBA en Documento Word abierto
Con este código escrito en VBA inyecta texto e imágenes en un documento de Word abierto. Puedes usar este enfoque para personalizar documentos o plantillas con contenido dinámico.

Este código asume que el documento de Word ya está abierto y contiene marcadores de posición como {{texto1}} y {{foto}} que se reemplazarán con texto e imágenes específicos.

```vb
Sub InyectarContenidoEnWord()
    Dim doc As Document
    Dim rango As Range
    Dim texto As String
    Dim imagenPath As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Texto a insertar
    texto = "JennyLab Is Pwn3r"

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\Users\JennyLab\SexyPics\imagen.jpg"

    ' Inyectar texto
    Set rango = doc.Content
    rango.Find.Text = "{{texto1}}"
    If rango.Find.Execute Then
        rango.Text = texto
    End If

    ' Inyectar imagen
    Set rango = doc.Content
    rango.Find.Text = "{{foto}}"
    If rango.Find.Execute Then
        rango.InlineShapes.AddPicture FileName:=imagenPath
    End If
End Sub
```




<!-- TOC --><a name="3117-resumen"></a>
#### 2.1.15 Resumen
**JavaScript:** Puedes usar el motor de Internet Explorer para ejecutar JavaScript en VBA.
**PowerShell:** Se ejecuta mediante WScript.Shell lanzando el comando powershell.
**Batch:** Similar a PowerShell, pero usando el comando cmd.exe.
**VBScript:** Puedes ejecutar archivos .vbs o incrustar código VBScript directamente en VBA.

Estos métodos permiten la ejecución de scripts o comandos de otros lenguajes desde VBA, lo cual puede ser útil para integraciones o tareas más complejas que necesiten un lenguaje adicional.


<!-- TOC --><a name="4-vbs-vbscript-visual-basic-script"></a>
## 3. VBS / VBScript / Visual Basic Script
<p style="text-align: justify;">
VBScript o Visual Basic Script. Es un lenguaje de scripting ligero, desarrollado por Microsoft. Diseñado para automatizar tareas dentro del ecosistema de Windows. Su estrecha integración con el sistema operativo y aplicaciones como Microsoft Office lo convierten en una herramienta interesante para automatización, interacción con aplicaciones y, en algunos casos, evaluaciones de seguridad y pruebas de penetración.

VBScript permite interactuar con componentes del sistema operativo y aplicaciones a través de objetos COM (Component Object Model). Por ejemplo, puedes utilizarlo para automatizar tareas en documentos de Word o Excel, enviar correos electrónicos a través de Outlook, o realizar operaciones avanzadas como escaneo de directorios, lectura de registros y manipulación de archivos. Esto lo hace atractivo para escenarios de Red Team y Pentesting, donde su capacidad para interactuar con recursos del sistema puede ser aprovechada para evaluar configuraciones de seguridad o realizar simulaciones de actividades maliciosas.

Un ejemplo típico es la creación de un objeto de Word para modificar un documento. Este tipo de interacción no solo permite automatizar tareas administrativas legítimas, sino que también puede ser utilizado por actores malintencionados para insertar macros o scripts que ejecuten acciones indeseadas. Además, gracias a su compatibilidad con WMI (Windows Management Instrumentation), VBScript puede ser empleado para recolectar información del sistema, como detalles de hardware y software, lo que lo convierte en una herramienta útil para reconocimiento.

Aunque VBScript ha sido descontinuado oficialmente por Microsoft en navegadores como Internet Explorer, sigue estando disponible en sistemas Windows, lo que lo mantiene relevante para ciertos contextos, especialmente en ambientes heredados. Es importante conocer su sintaxis y posibilidades, no solo para automatización y administración, sino también para identificar posibles vectores de ataque y fortalecer defensas.

Algunos conceptos fundamentales de VBScript incluyen el uso de declaraciones explícitas (Dim, Set), el manejo de estructuras condicionales (If...Then...Else) y bucles (For, While), así como la manipulación de objetos mediante sus métodos y propiedades. Este lenguaje es un excelente punto de partida para quienes buscan comprender la interacción de scripts con el sistema operativo y aplicaciones en un entorno de Windows, proporcionando una base sólida para actividades de Red Team y Pentesting.
</p>


<!-- TOC --><a name="48-inyectando-texto-e-imagen-en-un-documento-abierto"></a>
### 3.1. Inyectando texto e imagen en un documento abierto
<p style="text-align: justify;">
Esta técnica es una estrategia efectiva y versátil en el desarrollo de operaciones Red Team. La capacidad de inyectar contenido en un documento de Word abierto utilizando VBScript ofrece múltiples aplicaciones, desde personalizar documentos o plantillas con contenido dinámico hasta objetivos más avanzados relacionados con pruebas de seguridad y simulaciones de ataques. Al igual que con VBA, VBScript puede interactuar directamente con un objeto de Word para modificar su contenido. Este enfoque permite inyectar texto, imágenes u otros elementos dinámicos en tiempo de ejecución, proporcionando una poderosa herramienta para tareas automatizadas.

Una de las ventajas clave de esta técnica es la capacidad de generar documentos dinámicos adaptados a necesidades específicas. Por ejemplo, en un contexto legítimo, se puede automatizar la creación de informes personalizados, cartas con datos de clientes o cualquier tipo de documento empresarial que necesite ser generado en masa. Sin embargo, desde una perspectiva de pruebas de seguridad, esta misma capacidad puede explotarse para crear documentos maliciosos diseñados para engañar a usuarios o sistemas de análisis. Un ejemplo práctico es la gestión de plantillas personalizadas que contienen contenido dinámico, lo que permite generar documentos aparentemente auténticos pero diseñados para evadir controles de seguridad o ejecutar cargas útiles.

La habilidad de inyectar contenido en tiempo real también resulta útil para simular escenarios en los que un atacante pueda modificar un documento legítimo para insertar contenido malicioso. Esto incluye no solo texto, sino también imágenes, macros ocultas o incluso enlaces a recursos externos. Al interactuar directamente con un documento de Word abierto, VBScript proporciona un control granular sobre el contenido y formato del archivo, lo que lo convierte en una herramienta ideal para operaciones que requieran un alto nivel de personalización.

Además, esta técnica puede ser extendida para interactuar con otros componentes de Office, lo que amplía su utilidad en diversos entornos y escenarios. Por ejemplo, es posible combinarla con scripts para enviar automáticamente estos documentos generados por correo electrónico o almacenarlos en ubicaciones compartidas, facilitando una distribución masiva o controlada. Su integración con el modelo de objetos de Office hace que VBScript sea una opción poderosa y flexible para tareas tanto legítimas como de simulación de amenazas en un entorno controlado. Esto lo convierte en una herramienta indispensable para equipos de Red Team y profesionales de seguridad interesados en entender y mitigar riesgos relacionados con la automatización en entornos de Office.
</p>

```vb
Sub InyectarContenidoEnWord()
    Dim doc As Document
    Dim rango As Range
    Dim texto As String
    Dim imagenPath As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Texto a insertar
    texto = "JennyLab h4x0rs!!."

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\ruta\a\tu\imagen.jpg"

    ' Inyectar texto
    Set rango = doc.Content
    rango.Find.Text = "{{texto1}}"
    If rango.Find.Execute Then
        rango.Text = texto
    End If

    ' Inyectar imagen
    Set rango = doc.Content
    rango.Find.Text = "{{foto}}"
    If rango.Find.Execute Then
        rango.InlineShapes.AddPicture FileName:=imagenPath
    End If
End Sub
```

<!-- TOC --><a name="281-explicación-del-código"></a>
### 3.1.1. ¿Qué del código?
Este script en VBScript permite inyectar tanto texto como imágenes en un documento de Word abierto, utilizando el modelo de objetos COM para interactuar directamente con el archivo. Es una técnica poderosa y versátil que se puede usar en múltiples escenarios, desde automatización de tareas legítimas hasta simulaciones de seguridad en operaciones Red Team.

### 3.1.2. Definición de variables
El primer paso en el script es declarar y definir las variables necesarias. La referencia al objeto del documento de Word, el rango de búsqueda para localizar las marcas de posición, los valores del texto que se desea insertar, y la ruta de la imagen que se quiere incluir en el documento. Estas variables permiten que el script sea reutilizable y flexible, adaptándose fácilmente a diferentes necesidades o plantillas.

### 3.1.3. Inyección de texto
El script busca en el documento una cadena específica que actúa como marcador, en este caso {{texto1}}. Una vez encontrada, esta cadena es reemplazada por el texto especificado en las variables. Este enfoque es ideal para plantillas que requieren personalización dinámica, como la generación de contratos, informes o cartas. Además, permite una precisión exacta en la ubicación del contenido, lo que garantiza que el resultado final se ajuste al diseño del documento.

### 3.1.4. Inyección de imagen
De manera similar, el script busca una cadena que actúa como marcador para la imagen, por ejemplo {{foto}}. Una vez localizada, el script inserta la imagen especificada en la ruta proporcionada en esa posición. El script utiliza las capacidades del modelo de objetos de Word para ajustar automáticamente el tamaño y la posición de la imagen, garantizando que se integre de manera fluida en el diseño del documento. Esta funcionalidad es especialmente útil para generar documentos visualmente atractivos o para insertar logotipos, firmas digitales, gráficos u otros elementos visuales de manera automatizada.

### 3.1.5. Ampliación y personalización
Este enfoque puede ser extendido para manejar múltiples tipos de contenido dinámico, como tablas, gráficos o incluso vínculos a recursos externos. Además, se pueden implementar bucles para procesar varios documentos automáticamente, lo que permite trabajar con grandes volúmenes de datos o personalizar múltiples documentos en un solo proceso. Esto lo convierte en una herramienta valiosa tanto para tareas administrativas como para ejercicios de seguridad.

**Usos en Red Team y Pentesting:** En el contexto de pruebas de seguridad, este tipo de scripts puede ser utilizado para generar documentos señuelo que contienen cargas útiles maliciosas o para evaluar la capacidad de los sistemas de detección en identificar modificaciones sospechosas en documentos legítimos. La integración de contenido dinámico aumenta la credibilidad de estos documentos, lo que los hace más efectivos en simulaciones de ataques de ingeniería social o pruebas de phishing.

Este enfoque combina automatización y personalización, aprovechando el modelo de objetos de Word para crear documentos que satisfacen necesidades específicas, ya sea en tareas administrativas o en evaluaciones de seguridad. La facilidad con la que se puede modificar el contenido del documento mediante VBScript lo convierte en una herramienta potente y versátil, con aplicaciones prácticas en una variedad de entornos.

A continuación se presentan algunos ejemplos de cómo se puede utilizar VBScript para interactuar con documentos de Word


ℹ️ **NOTA:** En el siguiente código de ejemplo, se muestra el objeto principal en el que se basará toda la inyección de contenido en un documento de Word abierto

**Ejemplo:**
```vb
    CreateObject("Word.Application") 'Crea una instancia de la aplicacion Word en el entorno de VBScript.
    CreateObject("{000209FF-0000-0000-C000-000000000046}") 'Crea una instancia de la aplicación Word.
```

Esto mismo podría aplicarse a otros objetos de OLE, COM o la shell del sistema Windows. Lo cual es bastante interesante desde el punto de vista de un RedTeam a la hora de generar payloads. Investiga, 🛠️ y pwn3d. 

**Otros ejemplos de Uso:**

```vb
CreateObject("Excel.Application") 'Crea una instancia de la aplicación Excel en el entorno de VBScript.
CreateObject("PowerPoint.Application") 'Crea una instancia de la aplicación PowerPoint en el entorno de VBScript.
CreateObject("Outlook.Application") 'Crea una instancia de la aplicación Outlook en el entorno de VBScript.
CreateObject("Scripting.FileSystemObject") 'Crea una instancia del sistema de archivos para manipulación de archivos.
CreateObject("WScript.Shell") 'Crea una instancia del entorno de Shell de Windows.
CreateObject("InternetExplorer.Application") 'Crea una instancia del navegador Internet Explorer.
CreateObject("ADODB.Connection") 'Crea una instancia para gestionar conexiones a bases de datos.
CreateObject("MSXML2.XMLHTTP") 'Crea una instancia para realizar solicitudes HTTP.
CreateObject("SAPI.SpVoice") 'Crea una instancia del sistema de síntesis de voz de Windows.
CreateObject("Shell.Application") 'Crea una instancia para acceder a operaciones avanzadas del sistema de archivos.
```

**Más ejemplos de uso:**

💡**NOTA:** Creo que es importante decir que estas llamadas puedes hacerlas con PowerShell. Incluso interacturar para trabajar con VBScript o VBA y PowerShell o .NET. 

ℹ️ **NOTA:** Por ahora no se ha agregado el documento "Lenguaje PowerShell para VXerS o RedTeam". En el caso de finalmente no ser añadido, Está información será parte de este documento.

```vb
CreateObject("{000209FF-0000-0000-C000-000000000046}") 'Crea una instancia de la aplicación Word.
CreateObject("{00024500-0000-0000-C000-000000000046}") 'Crea una instancia de la aplicación Excel.
CreateObject("{91493441-5A91-11CF-8700-00AA0060263B}") 'Crea una instancia de la aplicación PowerPoint.
CreateObject("{0006F03A-0000-0000-C000-000000000046}") 'Crea una instancia de la aplicación Outlook.
CreateObject("{0D43FE01-F093-11CF-8940-00A0C9054228}") 'Crea una instancia del sistema de archivos (FileSystemObject).
CreateObject("{72C24DD5-D70A-438B-8A42-98424B88AFB8}") 'Crea una instancia del entorno de Shell de Windows.
CreateObject("{0002DF01-0000-0000-C000-000000000046}") 'Crea una instancia del navegador Internet Explorer.
CreateObject("{00000514-0000-0010-8000-00AA006D2EA4}") 'Crea una instancia de conexión a bases de datos (ADODB.Connection).
CreateObject("{F5078F32-C551-11D3-89B9-0000F81FE221}") 'Crea una instancia para realizar solicitudes HTTP (MSXML2.XMLHTTP).
CreateObject("{96749377-3391-11D2-9EE3-00C04F797396}") 'Crea una instancia del sistema de síntesis de voz (SAPI.SpVoice).
CreateObject("{13709620-C279-11CE-A49E-444553540000}") 'Crea una instancia para operaciones avanzadas del sistema de archivos (Shell.Application).
```



* **Abrir el documento:** El documento de Word se abre con Documents.Open y se asigna a una variable para su manipulación.
```vb
    Set doc = objWord.Documents.Open("C:\ruta\al\documento.docx")
```

* **Buscar y reemplazar:** Similar al ejemplo de VBA, se usa el objeto Find para buscar marcas específicas en el documento y luego insertar texto o imágenes.
* **Insertar texto:** Se utiliza el método InsertAfter para agregar texto al final del documento.
```vb
    doc.Content.InsertAfter "Hello kitty!! al final del documento."
```

<!-- TOC --><a name="282-consideraciones"></a>
#### 3.1.2. Consideraciones
Ambos métodos requieren que el archivo de Word esté abierto previamente o se abra desde el script.
<p style="text-align: justify;">
El uso de VBScript o VBA depende de tus preferencias, pero VBA es generalmente más potente ya que ofrece una integración más fluida con las aplicaciones de Microsoft.
En el caso de VBScript, si deseas modificar documentos de forma automatizada en una máquina sin interacción del usuario, necesitarás asegurarte de que Word esté instalado y configurado correctamente en el equipo.
Si lo que deseas es inyectar contenido de manera externa en un documento sin abrirlo (por ejemplo, desde otro archivo o aplicación), esto también sería posible, pero dependería de las bibliotecas de interop o las interfaces COM para interactuar con el documento sin que esté abierto en Word.

Este tipo de integración es bastante útil cuando trabajas con plantillas o procesos automatizados donde las partes del documento pueden cambiar dinámicamente, como en informes o generadores de documentos personalizados.
</p>

## 4. Introducción

En este documento, exploraremos cómo utilizar VBA (Visual Basic for Applications) y VBScript para automatizar tareas y manipular documentos de Word. Estos lenguajes de scripting son herramientas poderosas para desarrolladores y profesionales de TI que buscan automatizar procesos repetitivos y mejorar la eficiencia en el manejo de documentos.

### 3.1. ¿Qué es VBA?

VBA es un lenguaje de programación que se utiliza para automatizar tareas en aplicaciones de Microsoft Office, como Word, Excel y Access. Permite a los usuarios escribir scripts y macros para realizar tareas complejas de manera rápida y eficiente.

### 3.2. ¿Qué es VBScript?

VBScript es una versión ligera de Visual Basic que se utiliza principalmente para la automatización de tareas en sistemas Windows. Aunque no es tan potente como VBA, VBScript es útil para scripts más simples y para tareas de administración del sistema.

### 3.3. Objetivos del documento

- Aprender a utilizar VBA para manipular documentos de Word.
- Explorar ejemplos prácticos de scripts VBA y VBScript.
- Entender cómo ejecutar otros lenguajes de scripting desde VBA.
- Conocer las consideraciones y mejores prácticas al trabajar con estos lenguajes.

### 3.4. Estructura del documento

El documento está dividido en secciones que cubren diferentes aspectos del uso de VBA y VBScript. Cada sección incluye ejemplos de código y explicaciones detalladas para ayudar a los lectores a comprender y aplicar los conceptos presentados.

### 3.5. Audiencia
La audiencia principal de este documento son los expertos en RedTeam, desarrolladores, profesionales de TI y entusiastas de la tecnología interesados en aprender a utilizar VBA y VBScript para automatizar tareas y manipular documentos de Word. No se requiere experiencia previa en programación, pero se recomienda tener conocimientos básicos de scripting y programación. 

### 3.6. Requisitos previos
Para seguir los ejemplos y tutoriales de este documento, necesitarás un entorno de desarrollo que admita VBA y VBScript, como Microsoft Office o un editor de texto compatible con scripts de Windows. También se recomienda tener acceso a un sistema Windows para ejecutar los scripts y probar su funcionalidad.


## 2. VBA

### 2.2. Uso de VBA cómo lenguaje script para documentos
Vamos hacer una instrumentación común cómo la que se haría en un documento Word. Para hacer esto en VBA, puedes recorrer el contenido del documento de Word, buscando las cadenas {{ foto }} y {{ texto1 }}, y reemplazarlas por una imagen y un texto respectivamente. 

Aquí un ejemplo que puede ayudarte a entender mejor cómo hacerlo.

```vb
Sub InsertarContenido()
    Dim doc As Document
    Dim rango As Range
    Dim imagenPath As String
    Dim texto As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\Users\Public\\Documents\jennylogo.jpg"

    ' Texto a insertar
    texto = "JennyL4b Is Sexy!"

    ' Buscar y reemplazar {{ foto }} por la imagen
    Set rango = doc.Content
    With rango.Find
        .ClearFormatting
        .Text = "{{ foto }}"
        If .Execute Then
            ' Insertar la imagen en el lugar donde se encontró {{ foto }}
            rango.InlineShapes.AddPicture FileName:=imagenPath
        End If
    End With

    ' Buscar y reemplazar {{ texto1 }} por el texto deseado
    Set rango = doc.Content
    With rango.Find
        .ClearFormatting
        .Text = "{{ texto1 }}"
        If .Execute Then
            ' Reemplazar {{ texto1 }} por el texto
            rango.Text = texto
        End If
    End With
End Sub
```


#### 2.1.1. Explicación del código:
**Definición** | de variables:
**doc**  *se refiere al documento activo.*
**rango** es la parte del documento donde se busca y reemplaza el texto.
**imagenPath** contiene la ruta de la imagen que quieres insertar.
**texto** es el texto que reemplazará la cadena {{ texto1 }}.


#### 3.1.2. Búsqueda de {{ foto }}
Utiliza el objeto Find para buscar la cadena {{ foto }}.
Cuando se encuentra, la imagen especificada en imagenPath se inserta en esa posición.
Búsqueda de {{ texto1 }}:

De forma similar, busca {{ texto1 }} y lo reemplaza con el texto especificado en la variable texto.

#### 3.1.3. Consideraciones
Asegúrate de que el documento de Word esté abierto antes de ejecutar el código.
La ruta de la imagen debe ser válida y accesible desde el código VBA.
Este código asume que solo hay una aparición de {{ foto }} y {{ texto1 }}. Si hay varias, el código puede necesitar ajustes para iterar por todas las instancias.


### 3.1.4 Ejemplo básico para antender el Lenguaje
```vb
Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Sub PausarEjecucion()
    MsgBox "La ejecución se pausará durante 5 segundos"
    Sleep 5000 ' Pausa la ejecución por 5000 milisegundos (5 segundos)
    MsgBox "La ejecución ha reanudado"
End Sub
```


### 3.1.6 Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`
Este ejemplo usa la función `GetProcAddress` para obtener la dirección de una función dentro de una DLL cargada. Usaremos la DLL `kernel32.dll` como ejemplo.


```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Declare PtrSafe Function MessageBox Lib "user32.dll" Alias "MessageBoxA" (ByVal hwnd As Long, ByVal lpText As String, ByVal lpCaption As String, ByVal uType As Long) As LongSub CargarDLLyObtenerFuncion()
    Dim hModule As Long
    Dim pFunc As Long
    Dim resultado As Long    ' Cargar la DLL
    hModule = LoadLibrary("kernel32.dll")    If hModule = 0 Then
        MsgBox "Error al cargar la DLL."
        Exit Sub
    End If    ' Obtener la dirección de la función GetTickCount
    pFunc = GetProcAddress(hModule, "GetTickCount")    If pFunc = 0 Then
        MsgBox "Error al obtener la dirección de la función."
        Exit Sub
    End If    ' Llamar a la función GetTickCount (usando la dirección de la función)
    resultado = CallFunction(pFunc)    ' Mostrar el resultado (el número de milisegundos desde que el sistema arrancó)
    MsgBox "Resultado de GetTickCount: " & resultado
End SubFunction CallFunction(ByVal pFunc As Long) As Long
    ' Esta función usa la dirección de la función obtenida
    ' Llamada indirecta a la función GetTickCount
    ' Esto sería una simplificación; en un entorno real, se usarían mecanismos como "CallWindowProc" o APIs adicionales para invocar dinámicamente las funciones
    CallFunction = pFunc ' Simulación, solo para ilustrar el uso
End Function
```


### 3.1.7 Ejemplo de Código VBA para Llamar a `GetProcAddress` y `LoadLibrary`

Este ejemplo usa la función `GetProcAddress` para obtener la dirección de una función dentro de una DLL cargada. Usaremos la DLL `kernel32.dll` como ejemplo.

```vb
pFunc = GetProcAddress(hModule, "GetTickCount")
hModule = GetModuleHandle("kernel32.dll")
```


### 2.5. Lamadas a la GDI

```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function CreatePen Lib "gdi32.dll" (ByVal fnPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long

Sub CrearLapis()
    Dim hModule As Long
    Dim pCreatePen As Long
    Dim hPen As Long
    
    ' Cargar la librería gdi32.dll
    hModule = LoadLibrary("gdi32.dll")
    
    ' Obtener la dirección de la función CreatePen
    pCreatePen = GetProcAddress(hModule, "CreatePen")
    
    If pCreatePen <> 0 Then
        ' Crear un lápiz (solo como ejemplo, no dibuja en VBA directamente)
        hPen = CreatePen(0, 2, RGB(255, 0, 0)) ' Estilo sólido, grosor 2, color rojo
        MsgBox "Lápiz creado con éxito: " & hPen
    Else
        MsgBox "No se pudo cargar la función CreatePen."
    End If
End Sub
```


### 3.1.9 Llamada a ntdll.dll
```vb
Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpFileName As String) As Long
Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Declare PtrSafe Function NtQuerySystemInformation Lib "ntdll.dll" (ByVal SystemInformationClass As Long, ByVal SystemInformation As Long, ByVal SystemInformationLength As Long, ByRef ReturnLength As Long) As Long

Sub ConsultarInformacionDelSistema()
    Dim hModule As Long
    Dim pNtQuerySystemInformation As Long
    Dim result As Long
    Dim buffer As Long
    Dim length As Long
    
    ' Cargar la librería ntdll.dll
    hModule = LoadLibrary("ntdll.dll")
    
    ' Obtener la dirección de la función NtQuerySystemInformation
    pNtQuerySystemInformation = GetProcAddress(hModule, "NtQuerySystemInformation")
    
    If pNtQuerySystemInformation <> 0 Then
        ' Llamar a NtQuerySystemInformation para obtener información del sistema
        result = NtQuerySystemInformation(0, buffer, 0, length)
        
        ' Mostrar el resultado (sólo un ejemplo simple, puedes usar estructuras más complejas)
        MsgBox "Resultado de NtQuerySystemInformation: " & result
    Else
        MsgBox "No se pudo cargar la función NtQuerySystemInformation."
    End If
End Sub
```


### 3.1.10 Ejecutar JavaScript desde VBA
Para ejecutar JavaScript desde VBA, puedes utilizar el motor de JavaScript de Internet Explorer (en versiones más antiguas de Windows) a través de CreateObject("MSHTML.HTMLDocument"). Aquí tienes un ejemplo de cómo podrías ejecutar JavaScript en un objeto de navegador:

Esta técnica es más comúnmente usada cuando necesitas interactuar con un navegador web o manipular el DOM de una página.

```vb
Dim IE As Object
Set IE = CreateObject("InternetExplorer.Application")
IE.Visible = False
IE.Navigate "about:blank"

' Ejecuta JavaScript
IE.document.parentWindow.execScript "alert('Hola desde VBA!')", "JavaScript"
```


#### 3.1.11 Ejecución de PowerShell desde VBA
Para ejecutar PowerShell desde VBA, puedes usar WScript.Shell para ejecutar un script de 
PowerShell.

Este código ejecuta un comando de PowerShell directamente desde VBA. Puedes usar esto para ejecutar scripts de PowerShell o comandos de consola en un entorno de VBA.


```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "powershell -Command ""Write-Host 'Hello from PowerShell'"""
Set objShell = Nothing
```


### 3.1.12 Ejecutar Batch desde VBA
También puedes ejecutar scripts de Batch desde VBA de manera similar a cómo lo harías con PowerShell, utilizando (WScript.Shell).

* Aquí, el comando cmd.exe /C ejecuta un script de Batch (o simplemente un comando de consola)


```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "cmd.exe /C echo Hello from Batch"
Set objShell = Nothing
```


### 3.1.13 Ejecutar VBScript desde VBA
VBA y VBScript son lenguajes muy similares, y puedes invocar directamente VBScript desde VBA utilizando CreateObject("WScript.Shell") para ejecutar un archivo .vbs o directamente el código VBScript


#### 3.1.14. Ejecutar VBScript desde VBA: Cargando .vbs
Este código ejecuta un archivo .vbs desde VBA. Puedes usar esto para ejecutar scripts de VBScript almacenados en archivos .vbs. 

```vb
Dim objShell As Object
Set objShell = CreateObject("WScript.Shell")
objShell.Run "wscript.exe ""C:\ruta\al\script.vbs"""
Set objShell = Nothing
```

#### 3.1.15 Ejecutar VBScript desde VBA: Código embebido
Este código incrusta código VBScript directamente en VBA y lo ejecuta. Puedes usar esto para ejecutar scripts de VBScript sin necesidad de archivos externos. 

```vb
Dim vbScript As String
vbScript = "Set objShell = CreateObject(""WScript.Shell"")" & vbCrLf & _
           "objShell.Popup ""Hello from VBScript!""" & vbCrLf & _
           "Set objShell = Nothing"
CreateObject("WScript.Shell").Run "wscript.exe """ & vbScript & """", 0, True
```


### 3.1.16 Inyección: VBA en Documento Word abierto
Con este código escrito en VBA inyecta texto e imágenes en un documento de Word abierto. Puedes usar este enfoque para personalizar documentos o plantillas con contenido dinámico.

Este código asume que el documento de Word ya está abierto y contiene marcadores de posición como {{texto1}} y {{foto}} que se reemplazarán con texto e imágenes específicos.

```vb
Sub InyectarContenidoEnWord()
    Dim doc As Document
    Dim rango As Range
    Dim texto As String
    Dim imagenPath As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Texto a insertar
    texto = "JennyLab Is Pwn3r"

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\Users\JennyLab\SexyPics\imagen.jpg"

    ' Inyectar texto
    Set rango = doc.Content
    rango.Find.Text = "{{texto1}}"
    If rango.Find.Execute Then
        rango.Text = texto
    End If

    ' Inyectar imagen
    Set rango = doc.Content
    rango.Find.Text = "{{foto}}"
    If rango.Find.Execute Then
        rango.InlineShapes.AddPicture FileName:=imagenPath
    End If
End Sub
```




#### 3.1.17 Resumen
**JavaScript:** Puedes usar el motor de Internet Explorer para ejecutar JavaScript en VBA.
**PowerShell:** Se ejecuta mediante WScript.Shell lanzando el comando powershell.
**Batch:** Similar a PowerShell, pero usando el comando cmd.exe.
**VBScript:** Puedes ejecutar archivos .vbs o incrustar código VBScript directamente en VBA.

Estos métodos permiten la ejecución de scripts o comandos de otros lenguajes desde VBA, lo cual puede ser útil para integraciones o tareas más complejas que necesiten un lenguaje adicional.


## 4. VBS / VBScript / Visual Basic Script
<p style="text-align: justify;">
VBScript o Visual Basic Script. Es un lenguaje de scripting ligero, desarrollado por Microsoft. Diseñado para automatizar tareas dentro del ecosistema de Windows. Su estrecha integración con el sistema operativo y aplicaciones como Microsoft Office lo convierten en una herramienta interesante para automatización, interacción con aplicaciones y, en algunos casos, evaluaciones de seguridad y pruebas de penetración.

VBScript permite interactuar con componentes del sistema operativo y aplicaciones a través de objetos COM (Component Object Model). Por ejemplo, puedes utilizarlo para automatizar tareas en documentos de Word o Excel, enviar correos electrónicos a través de Outlook, o realizar operaciones avanzadas como escaneo de directorios, lectura de registros y manipulación de archivos. Esto lo hace atractivo para escenarios de Red Team y Pentesting, donde su capacidad para interactuar con recursos del sistema puede ser aprovechada para evaluar configuraciones de seguridad o realizar simulaciones de actividades maliciosas.

Un ejemplo típico es la creación de un objeto de Word para modificar un documento. Este tipo de interacción no solo permite automatizar tareas administrativas legítimas, sino que también puede ser utilizado por actores malintencionados para insertar macros o scripts que ejecuten acciones indeseadas. Además, gracias a su compatibilidad con WMI (Windows Management Instrumentation), VBScript puede ser empleado para recolectar información del sistema, como detalles de hardware y software, lo que lo convierte en una herramienta útil para reconocimiento.

Aunque VBScript ha sido descontinuado oficialmente por Microsoft en navegadores como Internet Explorer, sigue estando disponible en sistemas Windows, lo que lo mantiene relevante para ciertos contextos, especialmente en ambientes heredados. Es importante conocer su sintaxis y posibilidades, no solo para automatización y administración, sino también para identificar posibles vectores de ataque y fortalecer defensas.

Algunos conceptos fundamentales de VBScript incluyen el uso de declaraciones explícitas (Dim, Set), el manejo de estructuras condicionales (If...Then...Else) y bucles (For, While), así como la manipulación de objetos mediante sus métodos y propiedades. Este lenguaje es un excelente punto de partida para quienes buscan comprender la interacción de scripts con el sistema operativo y aplicaciones en un entorno de Windows, proporcionando una base sólida para actividades de Red Team y Pentesting.
</p>




### 4.8. Inyectando texto e imagen en un documento abierto
<p style="text-align: justify;">
Esta técnica es una estrategia efectiva y versátil en el desarrollo de operaciones Red Team. La capacidad de inyectar contenido en un documento de Word abierto utilizando VBScript ofrece múltiples aplicaciones, desde personalizar documentos o plantillas con contenido dinámico hasta objetivos más avanzados relacionados con pruebas de seguridad y simulaciones de ataques. Al igual que con VBA, VBScript puede interactuar directamente con un objeto de Word para modificar su contenido. Este enfoque permite inyectar texto, imágenes u otros elementos dinámicos en tiempo de ejecución, proporcionando una poderosa herramienta para tareas automatizadas.

Una de las ventajas clave de esta técnica es la capacidad de generar documentos dinámicos adaptados a necesidades específicas. Por ejemplo, en un contexto legítimo, se puede automatizar la creación de informes personalizados, cartas con datos de clientes o cualquier tipo de documento empresarial que necesite ser generado en masa. Sin embargo, desde una perspectiva de pruebas de seguridad, esta misma capacidad puede explotarse para crear documentos maliciosos diseñados para engañar a usuarios o sistemas de análisis. Un ejemplo práctico es la gestión de plantillas personalizadas que contienen contenido dinámico, lo que permite generar documentos aparentemente auténticos pero diseñados para evadir controles de seguridad o ejecutar cargas útiles.

La habilidad de inyectar contenido en tiempo real también resulta útil para simular escenarios en los que un atacante pueda modificar un documento legítimo para insertar contenido malicioso. Esto incluye no solo texto, sino también imágenes, macros ocultas o incluso enlaces a recursos externos. Al interactuar directamente con un documento de Word abierto, VBScript proporciona un control granular sobre el contenido y formato del archivo, lo que lo convierte en una herramienta ideal para operaciones que requieran un alto nivel de personalización.

Además, esta técnica puede ser extendida para interactuar con otros componentes de Office, lo que amplía su utilidad en diversos entornos y escenarios. Por ejemplo, es posible combinarla con scripts para enviar automáticamente estos documentos generados por correo electrónico o almacenarlos en ubicaciones compartidas, facilitando una distribución masiva o controlada. Su integración con el modelo de objetos de Office hace que VBScript sea una opción poderosa y flexible para tareas tanto legítimas como de simulación de amenazas en un entorno controlado. Esto lo convierte en una herramienta indispensable para equipos de Red Team y profesionales de seguridad interesados en entender y mitigar riesgos relacionados con la automatización en entornos de Office.
</p>

```vb
Sub InyectarContenidoEnWord()
    Dim doc As Document
    Dim rango As Range
    Dim texto As String
    Dim imagenPath As String

    ' Asume que el documento ya está abierto
    Set doc = ActiveDocument

    ' Texto a insertar
    texto = "JennyLab h4x0rs!!."

    ' Ruta de la imagen que quieres insertar
    imagenPath = "C:\ruta\a\tu\imagen.jpg"

    ' Inyectar texto
    Set rango = doc.Content
    rango.Find.Text = "{{texto1}}"
    If rango.Find.Execute Then
        rango.Text = texto
    End If

    ' Inyectar imagen
    Set rango = doc.Content
    rango.Find.Text = "{{foto}}"
    If rango.Find.Execute Then
        rango.InlineShapes.AddPicture FileName:=imagenPath
    End If
End Sub
```

#### 2.8.1. Explicación del código
Este script en VBScript permite inyectar tanto texto como imágenes en un documento de Word abierto, utilizando el modelo de objetos COM para interactuar directamente con el archivo. Es una técnica poderosa y versátil que se puede usar en múltiples escenarios, desde automatización de tareas legítimas hasta simulaciones de seguridad en operaciones Red Team.

Definición de variables:
El primer paso en el script es declarar y definir las variables necesarias. Estas incluyen la referencia al objeto del documento de Word, el rango de búsqueda para localizar las marcas de posición, los valores del texto que se desea insertar, y la ruta de la imagen que se quiere incluir en el documento. Estas variables permiten que el script sea reutilizable y flexible, adaptándose fácilmente a diferentes necesidades o plantillas.

Inyección de texto:
El script busca en el documento una cadena específica que actúa como marcador, en este caso {{texto1}}. Una vez encontrada, esta cadena es reemplazada por el texto especificado en las variables. Este enfoque es ideal para plantillas que requieren personalización dinámica, como la generación de contratos, informes o cartas. Además, permite una precisión exacta en la ubicación del contenido, lo que garantiza que el resultado final se ajuste al diseño del documento.

Inyección de imagen:
De manera similar, el script busca una cadena que actúa como marcador para la imagen, por ejemplo {{foto}}. Una vez localizada, el script inserta la imagen especificada en la ruta proporcionada en esa posición. El script utiliza las capacidades del modelo de objetos de Word para ajustar automáticamente el tamaño y la posición de la imagen, garantizando que se integre de manera fluida en el diseño del documento. Esta funcionalidad es especialmente útil para generar documentos visualmente atractivos o para insertar logotipos, firmas digitales, gráficos u otros elementos visuales de manera automatizada.

Ampliación y personalización:
Este enfoque puede ser extendido para manejar múltiples tipos de contenido dinámico, como tablas, gráficos o incluso vínculos a recursos externos. Además, se pueden implementar bucles para procesar varios documentos automáticamente, lo que permite trabajar con grandes volúmenes de datos o personalizar múltiples documentos en un solo proceso. Esto lo convierte en una herramienta valiosa tanto para tareas administrativas como para ejercicios de seguridad.

**Usos en Red Team y Pentesting:** En el contexto de pruebas de seguridad, este tipo de scripts puede ser utilizado para generar documentos señuelo que contienen cargas útiles maliciosas o para evaluar la capacidad de los sistemas de detección en identificar modificaciones sospechosas en documentos legítimos. La integración de contenido dinámico aumenta la credibilidad de estos documentos, lo que los hace más efectivos en simulaciones de ataques de ingeniería social o pruebas de phishing.

Este enfoque combina automatización y personalización, aprovechando el modelo de objetos de Word para crear documentos que satisfacen necesidades específicas, ya sea en tareas administrativas o en evaluaciones de seguridad. La facilidad con la que se puede modificar el contenido del documento mediante VBScript lo convierte en una herramienta potente y versátil, con aplicaciones prácticas en una variedad de entornos.

A continuación se presentan algunos ejemplos de cómo se puede utilizar VBScript para interactuar con documentos de Word

En el siguiente código se muestra el ejemplo princiapl en el qeu se basará toda la inyeciión de contenido en un documento de Word abierto.

```vb
    CreateObject("Word.Application") 'Crea una instancia de la aplicación Word en el entorno de VBScript.
```

* **Abrir el documento:** El documento de Word se abre con Documents.Open y se asigna a una variable para su manipulación.
```vb
    Set doc = objWord.Documents.Open("C:\ruta\al\documento.docx")
```

* **Buscar y reemplazar:** Similar al ejemplo de VBA, se usa el objeto Find para buscar marcas específicas en el documento y luego insertar texto o imágenes.
* **Insertar texto:** Se utiliza el método InsertAfter para agregar texto al final del documento.
```vb
    doc.Content.InsertAfter "Hello kitty!! al final del documento."
```

#### 2.8.2. Consideraciones
<p style="text-align: justify;">
Ambos métodos requieren que el archivo de Word esté abierto previamente o se abra desde el script.

El uso de VBScript o VBA depende de tus preferencias, pero VBA es generalmente más potente ya que ofrece una integración más fluida con las aplicaciones de Microsoft.
En el caso de VBScript, si deseas modificar documentos de forma automatizada en una máquina sin interacción del usuario, necesitarás asegurarte de que Word esté instalado y configurado correctamente en el equipo.
Si lo que deseas es inyectar contenido de manera externa en un documento sin abrirlo (por ejemplo, desde otro archivo o aplicación), esto también sería posible, pero dependería de las bibliotecas de interop o las interfaces COM para interactuar con el documento sin que esté abierto en Word.

Este tipo de integración es bastante útil cuando trabajas con plantillas o procesos automatizados donde las partes del documento pueden cambiar dinámicamente, como en informes o generadores de documentos personalizados.
</p>

