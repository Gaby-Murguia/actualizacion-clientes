VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Hoja5"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'VARIABLES
Dim mes As String, Año, CLAVE, cliente, fila_Tabla
Dim RANGO As Integer, fila
Dim wbCaptura As Workbook, tabla_cliente
Dim stopit As Boolean
Dim hora As Date




'AL DAR CLICK EN IMAGEN ACTUALIZAR ARRANCA EL PROGRAMA

Private Sub actualizar_cliente_Click()      'si no quieres que el usuario vea el proceso puedes desactivar la actualización de la pantalla durante la macro                                            'Application.ScreenUpdating = False 'al principio del proceso

  If (Range("f91").Value <> " " And Range("f82").Value <> " ") Then
   
    Año = Range("F82").Value
    mes = Range("F91").Value
   
   ' ABRIR ARCHIVO DE CONSULTA (CAPTURA)
   
    Application.DisplayAlerts = False                        'Apaga todas las alertas de Excel (para no mostrar ventana de actualizacion de datos).
  
On Error GoTo 1

    Set tabla_cliente = ThisWorkbook
    Set wbCaptura = Workbooks.Open("\\192.168.64.2\Usuarios\Eeo\Manufactura\Indicadores\Analisis de eficiencia\Analisis de Eficiencia\" & Año & ".xlsx", ReadOnly:=True, Notify:=False) 'Abre en modo solo lectura automaticamnete sin preguntar.
     
    wbCaptura.Sheets(mes).Select
    
    RANGO = 2                                                        'salto de fila en archivo captura
    CLAVE = Null
    fila = 2
    stopit = False
    cliente = "1525"
    hora = Now
   
    'FUNCION BORRAR DATOS ANTES DE ACTUALIZAR
    ThisWorkbook.Sheets(mes).Range("A2: AQ271").ClearContents
    
    ' make StatusBar visible
    Application.DisplayStatusBar = True
    Application.StatusBar = String(30, ChrW(9609)) & " BUSCANDO/CAPTURANDO CLIENTE..." & cliente
    
    'BUSCA CLIENTE EN CAPTURA Y LO ESCRIBE EN ARCHIVO DE cliente
    
    'SOLO ESTA LEYENDO LA PRIMERA FILA DE ARCHIVO CAPTURA.
    Do While RANGO <> 900                                            'BUSCARÀ HASTA LA CELDA 900 EN ARCHIVO CAPTURA coincidencias de cliente a actualizar.
        
       CLAVE = wbCaptura.Sheets(mes).Cells(RANGO, 2)
        
       CLAVE = Mid(CLAVE, 1, 4)                                     'extrae del campo clave 4 caracteres a partir del 1er carácter
       
       If CLAVE = cliente And (wbCaptura.Sheets(mes).Cells(RANGO, 24) <> 0) Then    'Revisa que la facturacion sea diferente de 0 para no extraer los pedidos muestra
            
            'BUSCA LA ULTIMA FILA VACIA EN TABLA_CLIENTE PARA CAPTURAR DATO ENCONTRADO.     revisar pedidos repetidos, o actualizar los datos.
            
            Do While stopit = False
                If Trim(tabla_cliente.Sheets(mes).Cells(fila, 1)) = "" Then
        
                    'Capturar celdas cliente: cliente
                    
                    'PEDIDO
                    tabla_cliente.Sheets(mes).Cells(fila, 1) = wbCaptura.Sheets(mes).Cells(RANGO, 1)
                    'CLAVE
                    tabla_cliente.Sheets(mes).Cells(fila, 2) = wbCaptura.Sheets(mes).Cells(RANGO, 2)
                    'MAQUINA Y TINTAS
                    tabla_cliente.Sheets(mes).Cells(fila, 3) = wbCaptura.Sheets(mes).Cells(RANGO, 3)
                    'TIPO DE CAMBIO
                    tabla_cliente.Sheets(mes).Cells(fila, 4) = wbCaptura.Sheets(mes).Cells(RANGO, 4)
                    'PRECIO
                    tabla_cliente.Sheets(mes).Cells(fila, 5) = wbCaptura.Sheets(mes).Cells(RANGO, 5)
                    'METROS
                    tabla_cliente.Sheets(mes).Cells(fila, 6) = wbCaptura.Sheets(mes).Cells(RANGO, 6)
                    'CANTIDAD SOLICITADA
                    tabla_cliente.Sheets(mes).Cells(fila, 7) = wbCaptura.Sheets(mes).Cells(RANGO, 7)
                    'BUENAS
                    tabla_cliente.Sheets(mes).Cells(fila, 8) = wbCaptura.Sheets(mes).Cells(RANGO, 8)
                    'MALAS
                    tabla_cliente.Sheets(mes).Cells(fila, 9) = wbCaptura.Sheets(mes).Cells(RANGO, 9)
                    '% DESPERDICIO
                    tabla_cliente.Sheets(mes).Cells(fila, 10) = wbCaptura.Sheets(mes).Cells(RANGO, 10)
                    '$ DESPERDICIO
                    tabla_cliente.Sheets(mes).Cells(fila, 11) = wbCaptura.Sheets(mes).Cells(RANGO, 13)
                    'TIEMPO REAL
                    tabla_cliente.Sheets(mes).Cells(fila, 12) = wbCaptura.Sheets(mes).Cells(RANGO, 16)
                    'TIEMPO ESTANDAR
                    tabla_cliente.Sheets(mes).Cells(fila, 13) = wbCaptura.Sheets(mes).Cells(RANGO, 17)
                    'COSTO EST.
                    tabla_cliente.Sheets(mes).Cells(fila, 14) = wbCaptura.Sheets(mes).Cells(RANGO, 18)
                    'COSTO DIRECTO
                    tabla_cliente.Sheets(mes).Cells(fila, 15) = wbCaptura.Sheets(mes).Cells(RANGO, 19)
                    'COSTO IND. EST.
                    tabla_cliente.Sheets(mes).Cells(fila, 16) = wbCaptura.Sheets(mes).Cells(RANGO, 20)
                    'COSTO INDIRECTO
                    tabla_cliente.Sheets(mes).Cells(fila, 17) = wbCaptura.Sheets(mes).Cells(RANGO, 21)
                    'COSTO TOTAL ESTANDAR
                    tabla_cliente.Sheets(mes).Cells(fila, 18) = wbCaptura.Sheets(mes).Cells(RANGO, 22)
                    'COSTO TOTAL
                    tabla_cliente.Sheets(mes).Cells(fila, 19) = wbCaptura.Sheets(mes).Cells(RANGO, 23)
                    'FACTURACION
                    tabla_cliente.Sheets(mes).Cells(fila, 20) = wbCaptura.Sheets(mes).Cells(RANGO, 24)
                    'FACTURACION TOTAL
                    tabla_cliente.Sheets(mes).Cells(fila, 21) = wbCaptura.Sheets(mes).Cells(RANGO, 25)
                    'UTILIDAD EST.
                    tabla_cliente.Sheets(mes).Cells(fila, 22) = wbCaptura.Sheets(mes).Cells(RANGO, 26)
                    'UTILIDAD
                    tabla_cliente.Sheets(mes).Cells(fila, 23) = wbCaptura.Sheets(mes).Cells(RANGO, 27)
                    '% UTILIDAD EST.
                    tabla_cliente.Sheets(mes).Cells(fila, 24) = wbCaptura.Sheets(mes).Cells(RANGO, 28)
                    '% UTILIDAD
                    tabla_cliente.Sheets(mes).Cells(fila, 25) = wbCaptura.Sheets(mes).Cells(RANGO, 29)
                    'MAQUINA
                    tabla_cliente.Sheets(mes).Cells(fila, 26) = wbCaptura.Sheets(mes).Cells(RANGO, 30)
                    'OPERADOR
                    tabla_cliente.Sheets(mes).Cells(fila, 27) = wbCaptura.Sheets(mes).Cells(RANGO, 31)
                    'SUPERVISOR
                    tabla_cliente.Sheets(mes).Cells(fila, 28) = wbCaptura.Sheets(mes).Cells(RANGO, 32)
                    'CONCEPTO/PROBLEMA PRINCIPAL.
                    tabla_cliente.Sheets(mes).Cells(fila, 29) = wbCaptura.Sheets(mes).Cells(RANGO, 46)
                    'DESCRIPCION
                    tabla_cliente.Sheets(mes).Cells(fila, 30) = wbCaptura.Sheets(mes).Cells(RANGO, 47)
                    'COMENTARIOS
                    tabla_cliente.Sheets(mes).Cells(fila, 31) = wbCaptura.Sheets(mes).Cells(RANGO, 60)
                     
                    'TIEMPOS MUERTOS 12 CELDAS TOTALES
                    tabla_cliente.Sheets(mes).Cells(fila, 32) = wbCaptura.Sheets(mes).Cells(RANGO, 48)
                    tabla_cliente.Sheets(mes).Cells(fila, 33) = wbCaptura.Sheets(mes).Cells(RANGO, 49)
                    tabla_cliente.Sheets(mes).Cells(fila, 34) = wbCaptura.Sheets(mes).Cells(RANGO, 50)
                    tabla_cliente.Sheets(mes).Cells(fila, 35) = wbCaptura.Sheets(mes).Cells(RANGO, 51)
                    tabla_cliente.Sheets(mes).Cells(fila, 36) = wbCaptura.Sheets(mes).Cells(RANGO, 52)
                    tabla_cliente.Sheets(mes).Cells(fila, 37) = wbCaptura.Sheets(mes).Cells(RANGO, 53)
                    tabla_cliente.Sheets(mes).Cells(fila, 38) = wbCaptura.Sheets(mes).Cells(RANGO, 54)
                    tabla_cliente.Sheets(mes).Cells(fila, 39) = wbCaptura.Sheets(mes).Cells(RANGO, 55)
                    tabla_cliente.Sheets(mes).Cells(fila, 40) = wbCaptura.Sheets(mes).Cells(RANGO, 56)
                    tabla_cliente.Sheets(mes).Cells(fila, 41) = wbCaptura.Sheets(mes).Cells(RANGO, 57)
                    tabla_cliente.Sheets(mes).Cells(fila, 42) = wbCaptura.Sheets(mes).Cells(RANGO, 58)
                    tabla_cliente.Sheets(mes).Cells(fila, 43) = wbCaptura.Sheets(mes).Cells(RANGO, 59)
                    
                    'LLAMADA A FUNCION SI HAY DATOS LOS NEGATIVOS
                     
                    If (tabla_cliente.Sheets(mes).Cells(fila, 24)) <= 0 Or tabla_cliente.Sheets(mes).Cells(fila, 25) <= 0 Then
                      Call negativos
                    End If
                    
                    stopit = True
                    
                Else
            
                    fila = fila + 1                                         'Gestiona la ultima fila vacia en tabla_Clientes para capturar.
                    
                End If
            Loop
       End If
       
       RANGO = RANGO + 1
       stopit = False
   Loop
   
   
   'CERRAR ARCHIVO CAPTURA, GUARDAR TABLA_CLIENTES Y ABRIR PESTAÑA DEL MES
   
   'Relinquish the StatusBar
   Application.StatusBar = False
   
   Application.DisplayAlerts = False                        'Apaga todas las alertas de Excel (para no mostrar ventana de guardar cambios.
   
   wbCaptura.Close                                          'Cerrar archivo de consultar (captura)
   
   Range("h87").Value = hora                                'Imprime la fecha y hora actual.
   Range("f82").Value = " "
   Range("f91").Value = " "
   
   tabla_cliente.Save                                       'Guardar archivo Actualizacion de cliente
   Sheets(mes).Select                                       'Seleccionar pestaña actualizada
   MsgBox ("CLIENTE: " + cliente + " MES: " + mes + " ACTUALIZADO CORRECTAMENTE.")
   
   Exit Sub


'GESTOR DE ERRORES.

1: If (Err.Number >= 0) Then

     tabla_cliente.Save
   
     Set fso = CreateObject("Scripting.FileSystemObject")             'Crea el objeto para usar la funciom fileExists
     
     If fso.FileExists("\\192.168.64.2\Usuarios\Eeo\Manufactura\Indicadores\Analisis de eficiencia\Analisis de Eficiencia\" & Año & ".xlsx") Then   'Comprueba si el archivo existe para cerrarlo sin que se produzca otro error.
       
       If (Err.Number <> 1004) Then         'Previene el cierre cuando el archivo no esta abierto.
        wbCaptura.Close
       End If
       
     End If
                
     MsgBox (" ¡ERROR AL TRATAR DE ACTUALIZAR LOS DATOS!                                                         Puede que el nombre o el mes del archivo sea incorrecto o no exista, o que la contraseña sea incorrecta.. ")
     Range("f82").Value = " "                           'BORRA LOS DATOS DEL MES Y EL AÑO.
     Range("f91").Value = " "
    
    End If
   End If
  
End Sub

'FUNCION PARA EXTRAER LOS NEGATIVOS

Private Sub negativos()

    Dim contFilaNeg As Integer, contCol
    
    'Buscar fila vacia en Negativos
    contFilaNeg = 2
    Do While ThisWorkbook.Sheets("Negativos").Cells(contFilaNeg, 1) <> ""
        contFilaNeg = contFilaNeg + 1
    Loop
    
    'MES
    ThisWorkbook.Sheets("Negativos").Cells(contFilaNeg, 1) = UCase(mes)
    
    'Capturar datos de hoja del mes a negativos
    For contCol = 1 To 43
        ThisWorkbook.Sheets("Negativos").Cells(contFilaNeg, contCol + 1) = tabla_cliente.Sheets(mes).Cells(fila, contCol)
    Next contCol
End Sub
  
 
    

  
       
      
      
      
    
    
    
    
  
