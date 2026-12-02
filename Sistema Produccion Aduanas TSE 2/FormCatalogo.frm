VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormCatalogo 
   Caption         =   "FormCatalogo"
   ClientHeight    =   3288
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   7728
   OleObjectBlob   =   "FormCatalogo.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "FormCatalogo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim filaSeleccionada As Long
Private Sub btnAgregar_Click()

    Dim hoja As Worksheet
    Dim fila As Long

    Set hoja = Sheets("CATALOGO_PARTES")

    fila = hoja.Cells(hoja.Rows.Count, 1).End(xlUp).Row + 1

    hoja.Cells(fila, 1).Value = txtParte.Value
    hoja.Cells(fila, 2).Value = cboTipo.Value
    hoja.Cells(fila, 3).Value = txtDescripcion.Value
    hoja.Cells(fila, 4).Value = txtComponentes.Value

    MsgBox "Parte agregada correctamente", vbInformation

    Call LimpiarCampos

End Sub
Private Sub btnBuscar_Click()

    Dim hoja As Worksheet
    Dim i As Long

    Set hoja = Sheets("CATALOGO_PARTES")

    For i = 2 To hoja.Cells(hoja.Rows.Count, 1).End(xlUp).Row

        If hoja.Cells(i, 1).Value = txtParte.Value Then

            filaSeleccionada = i

            cboTipo.Value = hoja.Cells(i, 2).Value
            txtDescripcion.Value = hoja.Cells(i, 3).Value
            txtComponentes.Value = hoja.Cells(i, 4).Value

            MsgBox "Parte encontrada", vbInformation

            Exit Sub

        End If

    Next i

    MsgBox "No encontrada", vbExclamation

End Sub
Private Sub btnEditar_Click()

    Dim hoja As Worksheet

    If filaSeleccionada = 0 Then

        MsgBox "Busca una parte primero", vbExclamation
        Exit Sub

    End If

    Set hoja = Sheets("CATALOGO_PARTES")

    hoja.Cells(filaSeleccionada, 1).Value = txtParte.Value
    hoja.Cells(filaSeleccionada, 2).Value = cboTipo.Value
    hoja.Cells(filaSeleccionada, 3).Value = txtDescripcion.Value
    hoja.Cells(filaSeleccionada, 4).Value = txtComponentes.Value

    MsgBox "Parte actualizada", vbInformation

End Sub
Private Sub btnEliminar_Click()

    Dim hoja As Worksheet

    If filaSeleccionada = 0 Then

        MsgBox "Busca una parte primero", vbExclamation
        Exit Sub

    End If

    If MsgBox("¿Eliminar parte?", vbYesNo + vbQuestion) = vbNo Then Exit Sub

    Set hoja = Sheets("CATALOGO_PARTES")

    hoja.Rows(filaSeleccionada).Delete

    MsgBox "Parte eliminada", vbInformation

    Call LimpiarCampos

End Sub
Private Sub btnLimpiar_Click()

    Call LimpiarCampos

End Sub
Private Sub UserForm_Click()

End Sub
Private Sub UserForm_Initialize()

    cboTipo.Clear

    cboTipo.AddItem "Freno"
    cboTipo.AddItem "Base"

End Sub
Sub LimpiarCampos()

    txtParte.Value = ""
    cboTipo.Value = ""
    txtDescripcion.Value = ""
    txtComponentes.Value = ""

    filaSeleccionada = 0

End Sub
