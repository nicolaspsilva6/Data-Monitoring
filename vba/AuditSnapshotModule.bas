Attribute VB_Name = "AuditSnapshotModule"
Option Explicit

Public Sub EnsureAuditMetaSheet()
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("_AuditMeta")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "_AuditMeta"

        ws.Range("A1").Value = "field"
        ws.Range("B1").Value = "value"
        ws.Range("A2").Value = "last_editor"
        ws.Range("A3").Value = "machine_name"
        ws.Range("A4").Value = "last_save_time"

        ws.Visible = xlSheetVeryHidden
    End If
End Sub

Public Sub UpdateAuditMeta()
    Dim ws As Worksheet

    EnsureAuditMetaSheet
    Set ws = ThisWorkbook.Worksheets("_AuditMeta")

    ws.Range("B2").Value = Environ$("Username")
    ws.Range("B3").Value = Environ$("ComputerName")
    ws.Range("B4").Value = Now
End Sub

Public Function GetProjectRootFromWorkbook() As String
    Dim workbookFolder As String
    Dim monitoredSuffix As String

    workbookFolder = ThisWorkbook.Path
    monitoredSuffix = "\monitored"

    If Len(workbookFolder) = 0 Then
        Err.Raise vbObjectError + 1000, , _
            "O arquivo ainda não foi salvo."
    End If

    ' Aceita os dois modelos:
    '
    ' 1) PastaProjeto\Arquivo.xlsm
    '    => snapshot em PastaProjeto\snapshots
    '
    ' 2) PastaProjeto\monitored\Arquivo.xlsm
    '    => snapshot em PastaProjeto\snapshots
    If StrComp( _
        Right$(workbookFolder, Len(monitoredSuffix)), _
        monitoredSuffix, _
        vbTextCompare _
    ) = 0 Then
        GetProjectRootFromWorkbook = _
            Left$(workbookFolder, Len(workbookFolder) - Len(monitoredSuffix))
    Else
        GetProjectRootFromWorkbook = workbookFolder
    End If
End Function

Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim parentFolder As String
    Dim slashPosition As Long

    If Len(Dir$(folderPath, vbDirectory)) > 0 Then Exit Sub

    slashPosition = InStrRev(folderPath, "\")
    If slashPosition = 0 Then
        Err.Raise vbObjectError + 1002, , _
            "Caminho de pasta inválido: " & folderPath
    End If

    parentFolder = Left$(folderPath, slashPosition - 1)

    If Len(Dir$(parentFolder, vbDirectory)) = 0 Then
        EnsureFolderExists parentFolder
    End If

    MkDir folderPath
End Sub

Public Sub WriteAuditLog(ByVal message As String)
    Dim logPath As String
    Dim fileNumber As Integer

    ' Log local da máquina de quem tentou salvar.
    ' Nunca interrompe o snapshot se não conseguir gravar o log.
    On Error Resume Next

    logPath = Environ$("TEMP") & "\ExcelAuditSnapshot.log"
    fileNumber = FreeFile

    Open logPath For Append As #fileNumber
    Print #fileNumber, Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
        " | " & message
    Close #fileNumber
End Sub

Public Sub CreateAuditSnapshot()
    Dim projectRoot As String
    Dim snapshotFolder As String
    Dim snapshotPath As String
    Dim baseFileName As String
    Dim extension As String
    Dim dotPosition As Long
    Dim attempt As Long
    Dim lastErrNumber As Long
    Dim lastErrDescription As String

    On Error GoTo ErrHandler

    ' Impede que uma cópia snapshot gere outro snapshot.
    If InStr(1, ThisWorkbook.Name, "_snapshot", vbTextCompare) > 0 Then Exit Sub

    projectRoot = GetProjectRootFromWorkbook()
    snapshotFolder = projectRoot & "\snapshots"

    EnsureFolderExists snapshotFolder

    dotPosition = InStrRev(ThisWorkbook.Name, ".")

    If dotPosition > 1 Then
        baseFileName = Left$(ThisWorkbook.Name, dotPosition - 1)
        extension = Mid$(ThisWorkbook.Name, dotPosition)
    Else
        baseFileName = ThisWorkbook.Name
        extension = ".xlsm"
    End If

    snapshotPath = snapshotFolder & "\" & baseFileName & "_snapshot" & extension

    WriteAuditLog "INÍCIO | Origem: " & ThisWorkbook.FullName
    WriteAuditLog "DESTINO | " & snapshotPath

    For attempt = 1 To 5
        Err.Clear

        On Error Resume Next
        ThisWorkbook.SaveCopyAs snapshotPath
        lastErrNumber = Err.Number
        lastErrDescription = Err.Description
        On Error GoTo ErrHandler

        If lastErrNumber = 0 And Len(Dir$(snapshotPath)) > 0 Then
            WriteAuditLog "SUCESSO | Tentativa " & attempt
            Exit Sub
        End If

        WriteAuditLog "FALHA | Tentativa " & attempt & _
                      " | Erro " & lastErrNumber & _
                      " - " & lastErrDescription

        Application.Wait Now + TimeValue("00:00:03")
        DoEvents
    Next attempt

    Err.Raise vbObjectError + 1003, , _
        "Não foi possível criar o snapshot após 5 tentativas." & vbCrLf & _
        "Último erro: " & lastErrNumber & " - " & lastErrDescription

ErrHandler:
    Dim errorNumber As Long
    Dim errorDescription As String

    errorNumber = Err.Number
    errorDescription = Err.Description

    WriteAuditLog "ERRO FINAL | " & errorNumber & " - " & errorDescription

    MsgBox "Falha ao gerar o snapshot de auditoria." & vbCrLf & vbCrLf & _
           "Erro: " & errorNumber & vbCrLf & _
           "Descrição: " & errorDescription & vbCrLf & vbCrLf & _
           "Arquivo aberto:" & vbCrLf & ThisWorkbook.FullName, _
           vbExclamation, "Auditoria"
End Sub

Public Sub TestarSnapshot()
    CreateAuditSnapshot
End Sub
