Option Explicit

Private Sub Workbook_Open()
    Application.EnableEvents = True
    EnsureAuditMetaSheet
    WriteAuditLog "Workbook_Open | Eventos=" & Application.EnableEvents
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    On Error GoTo ErrHandler

    WriteAuditLog "BeforeSave INÍCIO | Eventos=" & Application.EnableEvents

    UpdateAuditMeta

    ' Garante que nenhum outro código deixou os eventos desligados.
    Application.EnableEvents = True

    WriteAuditLog "BeforeSave FIM | Cancel=" & Cancel & _
                  " | Eventos=" & Application.EnableEvents
    Exit Sub

ErrHandler:
    WriteAuditLog "ERRO BeforeSave | " & Err.Number & " - " & Err.Description
    MsgBox "Erro antes de salvar: " & Err.Description, vbExclamation
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    On Error GoTo ErrHandler

    WriteAuditLog "AfterSave DISPAROU | Success=" & Success & _
                  " | Eventos=" & Application.EnableEvents

    If Success Then
        CreateAuditSnapshot
    Else
        WriteAuditLog "AfterSave: o Excel informou que o salvamento falhou."
    End If

    Exit Sub

ErrHandler:
    WriteAuditLog "ERRO AfterSave | " & Err.Number & " - " & Err.Description
    MsgBox "Erro após salvar: " & Err.Description, vbExclamation
End Sub
