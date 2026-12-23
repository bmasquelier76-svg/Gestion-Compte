Attribute VB_Name = "ModLicenceAnnuelle"
'===========================================================
' ModLicenceAnnuelle.bas - Office & Code
' Licence annuelle : une clé par SIRET et par année civile.
'
'  - Clé de l'année en cours : utilisation complète
'  - Clé de l'année suivante : acceptée (envoyée en avance)
'  - Clé de l'année précédente : acceptée jusqu'au 31 janvier
'  - Sinon : MODE CONSULTATION (ouvrir, rechercher, imprimer,
'    exporter) ; création et envoi bloqués
'  - Rappel à l'ouverture à partir du 1er décembre
'
' Option Private Module : aucune fonction utilisable depuis une
' cellule Excel ni depuis la liste des macros.
'===========================================================
Option Explicit
Option Private Module

Private Const DERNIER_JOUR_GRACE As Integer = 31      ' janvier


Private Function Tz() As String
    Dim p As Variant, q As Variant, i As Long, r As Long, s As String
    p = Array(233, 238, 189, 29, 79, 219, 120, 77, 49, 140, 195, 212, 81, 109, 13, 222, 152, 183, 255, 37, 16, 100, 200, 199, 238, 254, 131, 74)
    q = Array(173, 116, 238, 69, 132, 85, 29, 146, 67, 118, 191, 40, 11, 20, 48, 30, 108, 56, 231, 87, 221, 202, 143, 110, 130, 68, 105, 232)
    r = 97
    For i = 0 To UBound(p)
        r = (r * 37 + 11) Mod 251
        s = s & Chr((p(i) Xor q(UBound(q) - i) Xor r) And 255)
    Next i
    Tz = s
End Function

'===========================================================
' CLÉS
'===========================================================
Private Function CleAnnuelle(Siret As String, annee As Integer) As String
    Dim combined As String, i As Long, c As Long
    Dim h1 As Double, h2 As Double, h3 As Double
    combined = UCase(Replace(Trim(Siret), " ", "")) & ":" & annee & ":" & Tz()
    h1 = 5381: h2 = 7919: h3 = 3571
    For i = 1 To Len(combined)
        c = Asc(Mid(combined, i, 1))
        h1 = ((h1 * 31) + c) Mod 1048575
        h2 = ((h2 * 37) + c) Mod 1048575
        h3 = ((h3 * 41) + c) Mod 1048575
    Next i
    CleAnnuelle = Right("00000" & Hex(CLng(h1)), 5) & "-" & _
                  Right("00000" & Hex(CLng(h2)), 5) & "-" & _
                  Right("00000" & Hex(CLng(h3)), 5)
End Function

' Année couverte par la clé (0 si la clé ne correspond à aucune année proche)
Public Function AnneeDeLaCle(key As String, Siret As String) As Integer
    Dim y As Integer, k As String
    k = UCase(Trim(key))
    For y = Year(Date) - 1 To Year(Date) + 1
        If k = CleAnnuelle(Siret, y) Then AnneeDeLaCle = y: Exit Function
    Next y
End Function

' Utilisée par modLicence.ValidateKey
Public Function CleValide(key As String, Siret As String) As Boolean
    Dim y As Integer
    y = AnneeDeLaCle(key, Siret)
    If y = 0 Then Exit Function
    If y >= Year(Date) Then
        CleValide = True
    ElseIf y = Year(Date) - 1 And Month(Date) = 1 And Day(Date) <= DERNIER_JOUR_GRACE Then
        CleValide = True                            ' période de grâce
    End If
End Function


'===========================================================
' CONTRÔLES
'===========================================================

' À placer en tête de chaque action de création ou d'envoi
Public Function LicenceActive() As Boolean
    Dim rep As String
    If CleValide(GetSavedKey(), GetSavedSiret()) Then
        LicenceActive = True
        Exit Function
    End If

    rep = InputBox("Licence expirée : FacturePro est en MODE CONSULTATION." & vbCrLf & vbCrLf & _
                   "Vous pouvez consulter, rechercher, imprimer et exporter vos documents, " & _
                   "mais pas en créer ni en envoyer." & vbCrLf & vbCrLf & _
                   "Saisissez votre clé " & Year(Date) & " pour réactiver (format XXXXX-XXXXX-XXXXX) :", _
                   "Licence " & Year(Date))
    If Trim(rep) = "" Then Exit Function

    If CleValide(rep, GetSavedSiret()) Then
        SaveLicense GetSavedSiret(), UCase(Trim(rep)), GetSavedNom()
        Application.Caption = "Facture et Devis — Licencié à : " & GetSavedNom()
        MsgBox "Licence " & AnneeDeLaCle(rep, GetSavedSiret()) & " activée. Merci !", vbInformation, "Licence"
        LicenceActive = True
    Else
        MsgBox "Clé incorrecte pour le SIRET " & GetSavedSiret() & "." & vbCrLf & _
               "Contactez Office & Code pour obtenir votre clé " & Year(Date) & ".", vbExclamation, "Licence"
    End If
End Function

' Appelée par CheckLicense quand aucune clé valide n'est saisie : le fichier
' s'ouvre quand même, en consultation (les factures restent accessibles).
Public Function PasserEnConsultation() As Boolean
    Application.Caption = "Facture et Devis — MODE CONSULTATION (licence " & Year(Date) & " à renouveler)"
    MsgBox "FacturePro s'ouvre en MODE CONSULTATION." & vbCrLf & vbCrLf & _
           "Vos documents restent accessibles : consultation, recherche, impression, export." & vbCrLf & _
           "La création et l'envoi de factures, devis et avoirs sont bloqués " & _
           "jusqu'à la saisie de votre clé " & Year(Date) & "." & vbCrLf & vbCrLf & _
           "Contact : Office & Code", vbExclamation, "Licence à renouveler"
    PasserEnConsultation = True
End Function

' Appelée par CheckLicense quand la clé est valide
Public Sub RappelRenouvellement(key As String, Siret As String)
    Dim y As Integer
    y = AnneeDeLaCle(key, Siret)
    If y = 0 Then Exit Sub

    If y = Year(Date) - 1 Then
        MsgBox "Votre licence " & y & " est en période de grâce jusqu'au " & _
               Format(DateSerial(Year(Date), 1, DERNIER_JOUR_GRACE), "dd/mm/yyyy") & "." & vbCrLf & vbCrLf & _
               "Après cette date, FacturePro passera en mode consultation." & vbCrLf & _
               "Contactez Office & Code pour votre clé " & Year(Date) & ".", vbExclamation, "Licence à renouveler"
    ElseIf y = Year(Date) And Month(Date) = 12 Then
        MsgBox "Votre licence " & y & " arrive à échéance le 31/12/" & y & _
               " (période de grâce jusqu'au " & DERNIER_JOUR_GRACE & "/01/" & (y + 1) & ")." & vbCrLf & vbCrLf & _
               "Pensez à demander votre clé " & (y + 1) & " à Office & Code.", vbInformation, "Renouvellement"
    End If
End Sub
