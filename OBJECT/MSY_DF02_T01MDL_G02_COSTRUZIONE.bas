Option Compare Database
Option Explicit
' modulo temporaneo: costruisce le maschere del mini master, poi si toglie
Private Const M As String = "MSY_DF02_T01FRM_M01_TIPI_OGGETTO"
Private Const S1 As String = "MSY_DF02_T01FRM_S01_TIPI"
Private Const S2 As String = "MSY_DF02_T01FRM_S02_OGGETTI"
Private Function cm(ByVal x As Double) As Long
    cm = CLng(x * 567)
End Function
Private Sub Salva(f As Form, ByVal nome As String)
    Dim t As String
    t = f.Name
    DoCmd.Close acForm, t, acSaveYes
    DoCmd.Rename nome, acForm, t
End Sub
Private Sub Foglio(ByVal nome As String, ByVal src As String, v As Variant, ByVal cur As String, ByVal dbl As String)
    Dim f As Form, c As Control, i As Integer, p() As String, y As Double
    Set f = CreateForm()
    f.RecordSource = src
    f.DefaultView = 2
    f.AllowEdits = False: f.AllowAdditions = False: f.AllowDeletions = False
    y = 0.2
    For i = 0 To UBound(v)
        p = Split(v(i), "|")
        Set c = CreateControl(f.Name, acTextBox, acDetail, "", p(0), cm(4), cm(y), cm(Val(p(2))), cm(0.5))
        c.Name = p(0): c.ColumnWidth = cm(Val(p(2)))
        If dbl <> "" Then c.OnDblClick = dbl
        Set c = CreateControl(f.Name, acLabel, acDetail, p(0), "", cm(0.2), cm(y), cm(3.5), cm(0.5))
        c.Caption = p(1)
        y = y + 0.6
    Next
    If cur <> "" Then f.OnCurrent = cur
    Salva f, nome
End Sub
Private Sub Pulsante(f As Form, ByVal n As String, ByVal t As String, ByVal ev As String, ByVal x As Double)
    Dim c As Control
    Set c = CreateControl(f.Name, acCommandButton, acDetail, "", "", cm(x), cm(0.4), cm(2.7), cm(0.7))
    c.Name = n: c.Caption = t: c.OnClick = ev: c.HorizontalAnchor = 1
End Sub
Public Function DF02_Build() As String
    Dim f As Form, c As Control
    On Error GoTo ERR_
    Foglio S1, "MSY_DF02_T01SEL_G02_TIPI", Array("TIPO|Tipo|3.2", "NOTE_TIPO|Che cosa sono|5", "QUANTI|Quanti|1.6"), "=DF02_TipoScelto()", ""
    Foglio S2, "MSY_DF02_T01SEL_G03_SCELTI", Array("TIPO|Tipo|2.8", "OGGETTO|Oggetto (doppio clic = apre)|9.5", "MODIFICATO|Modificato|3.6", "COLLEGATA_A|Collegata a|12"), "", "=DF02_Apri()"
    Set f = CreateForm()
    f.Caption = "DF02 - Tipi di oggetto Access"
    f.DefaultView = 0: f.ScrollBars = 0: f.RecordSelectors = False: f.NavigationButtons = False: f.DividingLines = False
    f.Width = cm(24): f.Section(0).Height = cm(15): f.Section(0).BackColor = 16247773
    Set c = CreateControl(f.Name, acRectangle, acDetail, "", "", 0, 0, cm(24), cm(1.5))
    c.BackStyle = 1: c.BackColor = 8210719: c.BorderStyle = 0: c.HorizontalAnchor = 2
    Set c = CreateControl(f.Name, acLabel, acDetail, "", "", cm(0.3), cm(0.1), cm(14), cm(0.7))
    c.Caption = "DF02  -  TIPI DI OGGETTO ACCESS": c.FontSize = 14: c.FontBold = True: c.ForeColor = 16777215
    Set c = CreateControl(f.Name, acTextBox, acDetail, "", "", cm(0.3), cm(0.85), cm(14.5), cm(0.5))
    c.Name = "txtQuanti"
    c.ControlSource = "=""Database: "" & [CurrentProject].[Name] & ""   |   tipo "" & DF02_Tipo() & "": "" & DCount(""*"",""MSY_DF02_T01SEL_G03_SCELTI"") & "" oggetti"""
    c.ForeColor = 16247773: c.BackStyle = 0: c.BorderStyle = 0: c.Locked = True: c.TabStop = False: c.FontSize = 10
    Pulsante f, "cmdApri", "Apri oggetto", "=DF02_Apri()", 15.2
    Pulsante f, "cmdAggiorna", "Aggiorna", "=DF02_Aggiorna()", 18.1
    Pulsante f, "cmdChiudi", "Chiudi", "=DF02_Chiudi()", 21
    Set c = CreateControl(f.Name, acSubform, acDetail, "", "", cm(0.2), cm(1.7), cm(11.3), cm(13))
    c.Name = "sfTipi": c.SourceObject = S1: c.VerticalAnchor = 2
    Set c = CreateControl(f.Name, acSubform, acDetail, "", "", cm(11.7), cm(1.7), cm(12.1), cm(13))
    c.Name = "sfOggetti": c.SourceObject = S2: c.VerticalAnchor = 2: c.HorizontalAnchor = 2
    Salva f, M
    DF02_Build = "OK"
    Exit Function
ERR_:
    DF02_Build = "ERRORE " & Err.Number & " " & Err.Description
End Function
