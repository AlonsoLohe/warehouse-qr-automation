Private Sub Worksheet_Change(ByVal Target As Range)
    ' --- CONFIGURATION ---
    ' Triggered only when scanning in column J (From Row 3 downwards)
    If Intersect(Target, Me.Range("J3:J1048576")) Is Nothing Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Target.Value = "" Then Exit Sub

    ' Global error handler to prevent Excel events from getting stuck turned off
    On Error GoTo ErrorHandler

    Dim wsInv As Worksheet: Set wsInv = ThisWorkbook.Sheets("SPARE PARTS")
    Dim codigoEscaneado As String: codigoEscaneado = UCase(Trim(Target.Value))
    Dim numeroHerramienta As String
    Dim operacion As Integer
    Dim celdaBusqueda As Range
    Dim ultFilaHistorial As Long
    Dim cantidadActual As Long

    ' 1. Validate general format (e.g., EXAMPLE.CODE.0001.OUT)
    If Not codigoEscaneado Like "EXAMPLE.CODE.####.*" Then
        MsgBox "Invalid code format: " & codigoEscaneado, vbCritical
        GoTo LimpiarCelda
    End If

    ' 2. Extract tool number (the 4 digits from the code)
    numeroHerramienta = Mid(codigoEscaneado, 14, 4)

    ' 3. Determine operation type (.IN increases, .OUT decreases)
    If Right(codigoEscaneado, 3) = ".IN" Then
        operacion = 1
    ElseIf Right(codigoEscaneado, 4) = ".OUT" Then
        operacion = -1
    Else
        MsgBox "Suffix .IN or .OUT not found in the scanned code.", vbExclamation
        GoTo LimpiarCelda
    End If

    ' 4. Find the tool in column B of 'SPARE PARTS' (e.g., TOOL #1001)
    Dim herramientaABuscar As String
    herramientaABuscar = "TOOL #" & (1000 + CLng(numeroHerramienta))

    Set celdaBusqueda = wsInv.Columns("B").Find(What:=herramientaABuscar, LookIn:=xlValues, LookAt:=xlWhole)

    If celdaBusqueda Is Nothing Then
        MsgBox "Tool '" & herramientaABuscar & "' was not found in the inventory.", vbCritical
        GoTo LimpiarCelda
    End If

    ' Get the specific row index in SPARE PARTS
    Dim filaInventario As Long: filaInventario = celdaBusqueda.Row

    ' --- MINIMUM STOCK CONTROL ---
    ' 5. Verify available stock if the operation is an outgoing transaction (.OUT)
    cantidadActual = Val(wsInv.Cells(filaInventario, "L").Value)
   
    If operacion = -1 And cantidadActual <= 0 Then
        MsgBox "STOCK ERROR!" & vbCrLf & vbCrLf & _
               "Tool '" & herramientaABuscar & "' has no available stock (Quantity: 0)." & vbCrLf & _
               "The transaction cannot be processed.", vbCritical, "Insufficient Stock"
        GoTo LimpiarCelda
    End If

    ' 6. Update inventory quantity in column L of 'SPARE PARTS' and log history
    Application.EnableEvents = False
   
    ' Update quantity balance
    wsInv.Cells(filaInventario, "L").Value = cantidadActual + operacion

    ' --- REGISTER IN COLUMNS K AND L (HISTORY) ---
    ultFilaHistorial = Me.Cells(Me.Rows.Count, "K").End(xlUp).Row + 1
    If ultFilaHistorial < 3 Then ultFilaHistorial = 3
   
    Me.Range("K" & ultFilaHistorial).Value = codigoEscaneado
    Me.Range("L" & ultFilaHistorial).Value = Now
    Me.Range("L" & ultFilaHistorial).NumberFormat = "dd/mm/yy hh:mm:ss"

LimpiarCelda:
    ' Reset scan target cell and refocus safely
    On Error Resume Next
    Application.EnableEvents = False
    Target.ClearContents
    Target.Select
    Application.EnableEvents = True
    Exit Sub

ErrorHandler:
    ' Emergency reset if any unexpected system error occurs
    MsgBox "An unexpected system error occurred: " & Err.Description, vbCritical, "System Error"
    Application.EnableEvents = True
End Sub