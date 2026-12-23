Attribute VB_Name = "ExportPricer"
Option Explicit

' Export des donnees de marche vers New_pricer.html.
' La macro ecrit deux fichiers dans le dossier du classeur :
'   data_bloomberg.js  : lu automatiquement par le pricer (connexion Excel automatique)
'   data_bloomberg.csv : le meme contenu en CSV (choix manuel du fichier dans le pricer)
' DemarrerExport     : exporte la feuille BBG (Bloomberg) toutes les PERIODE_SECONDES secondes.
' DemarrerExportTest : exporte la feuille TEST (valeurs saisies a la main), pour essayer sans Bloomberg.
' ArreterExport      : arrete l'export.
' Auto_Open          : demarre l'export de la feuille BBG a l'ouverture du classeur.
' Sous Windows, chaque fichier est ecrit sous un nom temporaire puis renomme : le pricer ne lit jamais un fichier a moitie ecrit.
' Sur Mac, le fichier est reecrit sur place ; si le pricer le lit pendant l'ecriture, il le relit 2 secondes plus tard.

Private Const FEUILLE_BBG As String = "BBG"
Private Const FEUILLE_TEST As String = "TEST"
Private Const FICHIER_CSV As String = "data_bloomberg.csv"
Private Const FICHIER_JS As String = "data_bloomberg.js"
Private Const PERIODE_SECONDES As Long = 5
Private Const NB_COLONNES As Long = 7

Private ProchainExport As Date
Private Actif As Boolean
Private FeuilleActive As String

Public Sub DemarrerExport()
    Lancer FEUILLE_BBG
End Sub

Public Sub DemarrerExportTest()
    Lancer FEUILLE_TEST
End Sub

Private Sub Lancer(ByVal nom As String)
    ArreterExport
    FeuilleActive = nom
    Actif = True
#If Mac Then
    AutoriserFichiersMac
#End If
    ExporterDonnees
End Sub

#If Mac Then
' Excel pour Mac demande l'autorisation d'ecrire a cote du classeur : elle est demandee une seule fois, au demarrage
Private Sub AutoriserFichiersMac()
    Dim chemins As Variant, accorde As Boolean, prefixe As String
    On Error Resume Next
    If ThisWorkbook.Path = "" Then Exit Sub
    prefixe = ThisWorkbook.Path & Application.PathSeparator
    chemins = Array(prefixe & FICHIER_CSV, prefixe & FICHIER_JS)
    accorde = GrantAccessToMultipleFiles(chemins)
End Sub
#End If

Public Sub ArreterExport()
    On Error Resume Next
    If Actif Then Application.OnTime ProchainExport, NomMacro(), , False
    Actif = False
    Application.StatusBar = False
End Sub

Public Sub Auto_Open()
    DemarrerExport
End Sub

Public Sub Auto_Close()
    ArreterExport
End Sub

Private Function NomMacro() As String
    NomMacro = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!ExporterDonnees"
End Function

Public Sub ExporterDonnees()
    Dim ws As Worksheet, v As Variant, r As Long, c As Long, derniere As Long
    Dim ligne As String, csv As String, js As String, horodatage As String, dossier As String
    On Error GoTo Erreur
    If FeuilleActive = "" Then FeuilleActive = FEUILLE_BBG
    dossier = ThisWorkbook.Path
    If dossier = "" Then
        Application.StatusBar = "Export vers le pricer : enregistrez d'abord ce classeur dans le dossier du pricer."
        GoTo Suite
    End If
    If LCase$(Left$(dossier, 4)) = "http" Then
        Application.StatusBar = "Export vers le pricer : ce dossier est synchronise avec OneDrive. Copiez le dossier du pricer sur un disque local (par exemple C:\Pricer)."
        GoTo Suite
    End If
    Set ws = ThisWorkbook.Worksheets(FeuilleActive)
    derniere = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If derniere < 2 Then GoTo Suite
    v = ws.Range(ws.Cells(1, 1), ws.Cells(derniere, NB_COLONNES)).Value
    horodatage = Format(Now, "dd\/mm\/yyyy hh\:nn\:ss")
    csv = ""
    js = ""
    For r = 1 To derniere
        ligne = ""
        For c = 1 To NB_COLONNES
            If c > 1 Then ligne = ligne & ";"
            ligne = ligne & Texte(v(r, c))
        Next c
        csv = csv & ligne & vbCrLf
        js = js & EchapperJS(ligne) & "\n"
    Next r
    ligne = "PARAM;EXPORT;;" & horodatage & ";;;"
    csv = csv & ligne & vbCrLf
    js = js & EchapperJS(ligne) & "\n"
    ligne = "PARAM;PERIODE;;" & CStr(PERIODE_SECONDES) & ";;;"
    csv = csv & ligne & vbCrLf
    js = js & EchapperJS(ligne) & "\n"
    dossier = dossier & Application.PathSeparator
    Ecrire dossier & FICHIER_CSV, csv
    Ecrire dossier & FICHIER_JS, "window.__pricerData&&window.__pricerData({v:1,name:""" & EchapperJS(ThisWorkbook.Name) & _
        """,stamp:""" & horodatage & """,period:" & CStr(PERIODE_SECONDES) & ",csv:""" & js & """});"
    Application.StatusBar = "Export vers le pricer : feuille " & FeuilleActive & ", " & Format(Now, "hh\:nn\:ss")
Suite:
    On Error Resume Next
    If Actif Then
        ProchainExport = Now + TimeSerial(0, 0, PERIODE_SECONDES)
        Application.OnTime ProchainExport, NomMacro()
    End If
    Exit Sub
Erreur:
    Application.StatusBar = "Export vers le pricer : nouvel essai dans " & CStr(PERIODE_SECONDES) & " s (erreur " & CStr(Err.Number) & " : " & Err.Description & ")"
    Resume Suite
End Sub

Private Sub Ecrire(ByVal cible As String, ByVal contenu As String)
    Dim f As Integer, tmp As String, numero As Long, message As String
#If Mac Then
    ' Sur Mac, l'autorisation d'Excel porte sur le fichier lui-meme : il est reecrit sur place
    tmp = cible
#Else
    tmp = cible & ".tmp"
#End If
    f = FreeFile
    On Error GoTo Echec
    Open tmp For Output As #f
    Print #f, contenu;
    Close #f
#If Mac Then
    Exit Sub
#Else
    On Error Resume Next
    Kill cible
    On Error GoTo 0
    Name tmp As cible
    Exit Sub
#End If
Echec:
    ' Le fichier temporaire est referme avant de signaler l'erreur : l'essai suivant peut le rouvrir
    numero = Err.Number
    message = Err.Description
    Close #f
    Err.Raise numero, , message
End Sub

' Valeur d'une cellule en texte : nombres avec une virgule decimale, dates en jj/mm/aaaa, erreurs en #N/A
Private Function Texte(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then
        Texte = "#N/A"
    ElseIf IsEmpty(v) Then
        Texte = ""
    ElseIf VarType(v) = vbDate Then
        If v = Int(v) Then
            Texte = Format(v, "dd\/mm\/yyyy")
        Else
            Texte = Format(v, "dd\/mm\/yyyy hh\:nn\:ss")
        End If
    ElseIf VarType(v) = vbString Then
        Texte = Replace(Replace(Replace(CStr(v), ";", ","), vbCr, " "), vbLf, " ")
    ElseIf VarType(v) = vbBoolean Then
        Texte = CStr(v)
    ElseIf IsNumeric(v) Then
        s = Trim$(Str$(v))
        If Left$(s, 1) = "." Then s = "0" & s
        If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
        Texte = Replace(s, ".", ",")
    Else
        Texte = CStr(v)
    End If
End Function

' Texte pour une chaine JavaScript : tout caractere hors ASCII est ecrit \uXXXX (le fichier .js reste en ASCII pur)
Private Function EchapperJS(ByVal s As String) As String
    Dim i As Long, ch As String, code As Long, res As String
    res = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 92
                res = res & "\\"
            Case 34
                res = res & "\" & Chr$(34)
            Case 32 To 126
                res = res & ch
            Case 9, 10, 13
                res = res & " "
            Case Else
                res = res & "\u" & Right$("0000" & Hex$(code), 4)
        End Select
    Next i
    EchapperJS = res
End Function
