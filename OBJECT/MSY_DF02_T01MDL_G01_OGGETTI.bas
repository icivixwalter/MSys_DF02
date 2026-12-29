Option Compare Database
Option Explicit
' MSY_DF02_T01MDL_G01_OGGETTI - mini master dei tipi di oggetto Access (DF02).
' A sinistra i tipi della tabella MSys_DF02_TIPO_OGGETTO, a destra gli oggetti di quel tipo nel database aperto.
' Proprietario: MSys_DF02.mdb; nel gestore GE_MSys_DF02.mdb c'e' una copia: si corregge nel proprietario (R1).
Private Const F_M As String = "MSY_DF02_T01FRM_M01_TIPI_OGGETTO"
Private mTipo As String

' la maschera del mini master: aperta da sola oppure dentro la finestra unica del gestore (controllo sfCorpo)
Private Function FM() As Form
    Dim f As Form
    For Each f In Forms
        If f.Name = F_M Then Set FM = f: Exit Function
        If f.Name Like "MSY_*_T00FRM_M01_GESTIONE" Then Set FM = f!sfCorpo.Form
    Next
End Function

Public Function DF02_Tipo() As String
    DF02_Tipo = IIf(mTipo = "", "TUTTI", mTipo)
End Function

' riga scelta a sinistra: l'elenco a destra mostra gli oggetti di quel tipo
Public Function DF02_TipoScelto() As Boolean
    Dim t As String
    On Error Resume Next
    t = Nz(FM()!sfTipi.Form!TIPO, "")
    If t = "" Or t = mTipo Then Exit Function
    mTipo = t
    FM()!sfOggetti.Form.Requery
    FM()!txtQuanti.Requery
    DF02_TipoScelto = True
End Function

Public Function DF02_Aggiorna() As Boolean
    FM()!sfTipi.Form.Requery
    FM()!sfOggetti.Form.Requery
    FM()!txtQuanti.Requery
    DF02_Aggiorna = True
End Function

' apre l'oggetto scelto a destra. Macro, moduli e query di comando si aprono solo in struttura: niente si esegue per sbaglio
Public Function DF02_Apri() As Boolean
    Dim n As String, t As String
    On Error GoTo ERR_
    n = Nz(FM()!sfOggetti.Form!OGGETTO, ""): t = Nz(FM()!sfOggetti.Form!TIPO, "")
    If n = "" Then Exit Function
    Select Case t
        Case "TABLE", "TABLES_LINK": DoCmd.OpenTable n, acViewNormal, acReadOnly
        Case "QUERY"
            If CurrentDb.QueryDefs(n).Type = 0 Then DoCmd.OpenQuery n, acViewNormal, acReadOnly Else DoCmd.OpenQuery n, acViewDesign
        Case "FORMS": If n <> F_M Then DoCmd.OpenForm n, acDesign
        Case "REPORTS": DoCmd.OpenReport n, acViewDesign
        Case "MACRO": DoCmd.SelectObject acMacro, n, True
        Case "MODULES": DoCmd.OpenModule n
    End Select
    DF02_Apri = True
    Exit Function
ERR_:
    MsgBox "Oggetto non aperto: " & n & vbCrLf & Err.Description, vbExclamation, "DF02"
End Function

Public Function DF02_Chiudi() As Boolean
    ' dentro la finestra unica chiude la finestra
    If CurrentProject.AllForms(F_M).IsLoaded Then DoCmd.Close acForm, F_M, acSaveNo Else DoCmd.Close acForm, FM().Parent.Name, acSaveNo
End Function
