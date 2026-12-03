Attribute VB_Name = "modMastermind"
'===============================================================================
'  MASTERMIND pour Excel (VBA) - classeur .xlsb / .xlsm
'
'  Lancement : Alt+F8 -> "Mastermind" -> Exécuter
'  La macro crée (ou recrée) une feuille "Mastermind" et le jeu démarre dessus.
'
'  But : trouver la combinaison secrète de 4 couleurs (parmi 6, une couleur
'  peut apparaître plusieurs fois) en 10 essais maximum.
'     pion rouge = bonne couleur à la bonne place
'     pion blanc = bonne couleur mais mal placée
'
'  Commandes :
'     Touches 1 à 6 (ou clic sur la palette) : ajouter une couleur
'     Retour arrière / Suppr  (ou "Effacer") : enlever la dernière couleur
'     Entrée                  (ou "Valider") : valider l'essai
'     Echap                                  : quitter
'
'  Windows uniquement (API user32 / kernel32), Excel 32 ou 64 bits.
'===============================================================================
Option Explicit

Private Type POINTAPI
    X As Long
    Y As Long
End Type

#If VBA7 Then
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'--- Règles ---------------------------------------------------------------------
Private Const NPEG As Long = 4           ' pions par combinaison
Private Const NCOL As Long = 6           ' nombre de couleurs
Private Const NTRY As Long = 10          ' nombre d'essais

'--- Disposition ----------------------------------------------------------------
Private Const SECRET_ROW As Long = 4
Private Const FIRST_ROW As Long = 7      ' essai i à la ligne FIRST_ROW + 2*i
Private Const NUM_COL As Long = 2        ' numéro de l'essai
Private Const MARK_COL As Long = 3       ' flèche de l'essai en cours
Private Const PEG_COL As Long = 5        ' pion j à la colonne PEG_COL + 2*j
Private Const FB_COL As Long = 14        ' indices : colonnes FB_COL .. FB_COL+3
Private Const PAL_ROW As Long = 28       ' palette (colonne PEG_COL + 2*k)
Private Const BTN_ROW As Long = 31
Private Const MSG_ROW As Long = 33

'--- Touches --------------------------------------------------------------------
Private Const VK_LBUTTON As Long = &H1
Private Const VK_BACK As Long = &H8
Private Const VK_RETURN As Long = &HD
Private Const VK_ESCAPE As Long = &H1B
Private Const VK_SPACE As Long = &H20
Private Const VK_DELETE As Long = &H2E

'--- Couleurs -------------------------------------------------------------------
Private PegColor(1 To NCOL) As Long
Private cBg As Long, cBoard As Long, cHole As Long, cBtn As Long, cActive As Long

'--- Etat -----------------------------------------------------------------------
Private WS As Worksheet
Private Secret(0 To NPEG - 1) As Long
Private Guess(0 To NPEG - 1) As Long
Private Filled As Long, TryN As Long
Private PrevKey(0 To 255) As Boolean

'===============================================================================
'  POINT D'ENTREE
'===============================================================================
Public Sub Mastermind()
    Dim quitGame As Boolean

    On Error GoTo Fin

    InitColors
    CreateSheet
    Randomize

    Application.EnableCancelKey = xlDisabled
    Application.Interactive = False
    On Error Resume Next
    AppActivate Application.Caption
    On Error GoTo Fin

    Do
        quitGame = PlayGame()
        If quitGame Then Exit Do
        quitGame = WaitAfterGame()
    Loop Until quitGame

Fin:
    Dim errNum As Long, errDesc As String
    errNum = Err.Number: errDesc = Err.Description
    Application.Interactive = True
    Application.ScreenUpdating = True
    Application.EnableCancelKey = xlInterrupt
    If Not WS Is Nothing Then
        On Error Resume Next
        WS.ScrollArea = ""
        On Error GoTo 0
    End If
    If errNum <> 0 Then
        MsgBox "Erreur " & errNum & " : " & errDesc, vbExclamation, "Mastermind"
    End If
End Sub

'===============================================================================
'  PARTIE  (True = quitter, False = partie terminée)
'===============================================================================
Private Function PlayGame() As Boolean
    Dim j As Long, k As Long, addK As Long
    Dim kBack As Boolean, kEnter As Boolean, kEsc As Boolean, lb As Boolean
    Dim c As Range

    For j = 0 To NPEG - 1
        Secret(j) = Int(Rnd() * NCOL) + 1
    Next j
    TryN = 0: Filled = 0

    DrawBoard
    DrawMarker
    ShowMsg "Trouve la combinaison secrète !", RGB(200, 200, 230)
    ResetKeys

    Do
        DoEvents

        kEsc = Pressed(VK_ESCAPE)
        kBack = Pressed(VK_BACK) Or Pressed(VK_DELETE)
        kEnter = Pressed(VK_RETURN)
        lb = Pressed(VK_LBUTTON)
        addK = 0
        For k = 1 To NCOL
            If Pressed(&H30 + k) Or Pressed(&H60 + k) Then addK = k
        Next k

        If kEsc Then PlayGame = True: Exit Function

        If lb Then
            Set c = CellUnderMouse()
            If Not c Is Nothing Then
                ' Palette
                If c.Row = PAL_ROW Or c.Row = PAL_ROW + 1 Then
                    k = c.Column - PEG_COL
                    If k >= 0 And k Mod 2 = 0 Then
                        k = k \ 2 + 1
                        If k <= NCOL Then addK = k
                    End If
                ' Boutons
                ElseIf c.Row = BTN_ROW Then
                    If c.Column >= PEG_COL And c.Column <= PEG_COL + 3 Then kBack = True
                    If c.Column >= PEG_COL + 5 And c.Column <= PEG_COL + 8 Then kEnter = True
                ' Clic sur un pion de l'essai en cours : on l'enlève (et ceux d'après)
                ElseIf c.Row = FIRST_ROW + 2 * TryN Then
                    k = c.Column - PEG_COL
                    If k >= 0 And k Mod 2 = 0 Then
                        k = k \ 2
                        If k < Filled Then
                            Do While Filled > k
                                RemovePeg
                            Loop
                        End If
                    End If
                End If
            End If
        End If

        If addK > 0 Then AddPeg addK
        If kBack Then RemovePeg
        If kEnter Then
            If Validate() Then PlayGame = False: Exit Function
        End If

        Sleep 10
    Loop
End Function

Private Function WaitAfterGame() As Boolean
    Dim c As Range
    ResetKeys
    Do
        DoEvents
        If Pressed(VK_ESCAPE) Then WaitAfterGame = True: Exit Function
        If Pressed(VK_RETURN) Or Pressed(VK_SPACE) Then WaitAfterGame = False: Exit Function
        If Pressed(VK_LBUTTON) Then
            Set c = CellUnderMouse()
            If Not c Is Nothing Then
                If c.Row = BTN_ROW And c.Column >= PEG_COL + 5 And c.Column <= PEG_COL + 8 Then
                    WaitAfterGame = False: Exit Function
                End If
            End If
        End If
        Sleep 15
    Loop
End Function

'===============================================================================
'  LOGIQUE
'===============================================================================
Private Sub AddPeg(ByVal k As Long)
    If Filled >= NPEG Then Exit Sub
    Guess(Filled) = k
    DrawPeg FIRST_ROW + 2 * TryN, Filled, k
    Filled = Filled + 1
End Sub

Private Sub RemovePeg()
    If Filled = 0 Then Exit Sub
    Filled = Filled - 1
    DrawPeg FIRST_ROW + 2 * TryN, Filled, 0
End Sub

' Valide l'essai en cours. Renvoie True si la partie est terminée.
Private Function Validate() As Boolean
    Dim j As Long, k As Long, black As Long, white As Long
    Dim cs(1 To NCOL) As Long, cg(1 To NCOL) As Long
    Dim row As Long, best As Long, txt As String

    If Filled < NPEG Then
        ShowMsg "Il faut " & NPEG & " couleurs avant de valider.", RGB(255, 180, 80)
        Exit Function
    End If

    For j = 0 To NPEG - 1
        If Guess(j) = Secret(j) Then
            black = black + 1
        Else
            cs(Secret(j)) = cs(Secret(j)) + 1
            cg(Guess(j)) = cg(Guess(j)) + 1
        End If
    Next j
    For k = 1 To NCOL
        white = white + IIf(cs(k) < cg(k), cs(k), cg(k))
    Next k

    row = FIRST_ROW + 2 * TryN
    For j = 0 To NPEG - 1
        With WS.Cells(row, FB_COL + j)
            .Font.Name = "Wingdings"
            .Font.Size = 10
            If j < black Then
                .Value = "l"
                .Font.Color = RGB(235, 40, 40)
            ElseIf j < black + white Then
                .Value = "l"
                .Font.Color = RGB(255, 255, 255)
            Else
                .Value = Chr(161)
                .Font.Color = RGB(80, 80, 100)
            End If
        End With
    Next j

    TryN = TryN + 1
    Filled = 0

    If black = NPEG Then
        RevealSecret
        txt = "BRAVO ! Trouvé en " & TryN & " essai" & IIf(TryN > 1, "s", "") & "."
        best = LoadRecord("MastermindRecord")
        If best = 0 Or TryN < best Then
            SaveRecord "MastermindRecord", TryN
            txt = txt & "  NOUVEAU RECORD !"
        End If
        ShowMsg txt & "   Entrée : rejouer   Echap : quitter", RGB(110, 255, 130)
        ClearMarker
        Validate = True
    ElseIf TryN >= NTRY Then
        RevealSecret
        ShowMsg "PERDU ! Voici la combinaison.   Entrée : rejouer   Echap : quitter", RGB(255, 90, 90)
        ClearMarker
        Validate = True
    Else
        ShowMsg black & " bien placé(s), " & white & " mal placé(s).", RGB(200, 200, 230)
        DrawMarker
    End If
End Function

'===============================================================================
'  AFFICHAGE
'===============================================================================
' k = 0 : trou vide, sinon couleur k
Private Sub DrawPeg(ByVal row As Long, ByVal j As Long, ByVal k As Long)
    With WS.Cells(row, PEG_COL + 2 * j)
        .Font.Name = "Wingdings"
        .Font.Size = 16
        If k = 0 Then
            .Value = Chr(161)                 ' cercle vide
            .Font.Color = cHole
        Else
            .Value = "l"                      ' disque plein
            .Font.Color = PegColor(k)
        End If
    End With
End Sub

Private Sub RevealSecret()
    Dim j As Long
    For j = 0 To NPEG - 1
        DrawPeg SECRET_ROW, j, Secret(j)
    Next j
End Sub

Private Sub DrawMarker()
    Dim i As Long
    For i = 0 To NTRY - 1
        With WS.Cells(FIRST_ROW + 2 * i, MARK_COL)
            If i = TryN Then
                .Value = Chr(232)             ' flèche (Wingdings)
            Else
                .Value = ""
            End If
        End With
        WS.Range(WS.Cells(FIRST_ROW + 2 * i, PEG_COL - 1), WS.Cells(FIRST_ROW + 2 * i, PEG_COL + 2 * NPEG - 1)).Interior.Color = _
            IIf(i = TryN, cActive, cBoard)
    Next i
End Sub

Private Sub ClearMarker()
    Dim i As Long
    For i = 0 To NTRY - 1
        WS.Cells(FIRST_ROW + 2 * i, MARK_COL).Value = ""
        WS.Range(WS.Cells(FIRST_ROW + 2 * i, PEG_COL - 1), WS.Cells(FIRST_ROW + 2 * i, PEG_COL + 2 * NPEG - 1)).Interior.Color = cBoard
    Next i
End Sub

Private Sub DrawBoard()
    Dim i As Long, j As Long, k As Long, row As Long, best As Long

    Application.ScreenUpdating = False
    WS.ScrollArea = ""
    WS.Cells.Clear
    With WS.Range("A1:AF40")
        .Interior.Color = cBg
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Color = RGB(225, 225, 240)
        .NumberFormat = "@"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    WS.Columns("A:AF").ColumnWidth = 2.86    ' ~25 pixels
    WS.Rows("1:40").RowHeight = 15
    WS.Rows(1).RowHeight = 24
    For i = 0 To NTRY
        WS.Rows(FIRST_ROW + 2 * i - 1).RowHeight = 6   ' lignes d'espacement fines
    Next i
    WS.Rows(SECRET_ROW).RowHeight = 24
    WS.Rows(PAL_ROW).RowHeight = 24
    For i = 0 To NTRY - 1
        WS.Rows(FIRST_ROW + 2 * i).RowHeight = 22
    Next i

    ' Titre
    With WS.Cells(1, NUM_COL)
        .Value = "M A S T E R M I N D"
        .HorizontalAlignment = xlLeft
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 200, 60)
    End With

    ' Combinaison secrète (cachée)
    WS.Range(WS.Cells(SECRET_ROW, PEG_COL - 1), WS.Cells(SECRET_ROW, PEG_COL + 2 * NPEG - 1)).Interior.Color = RGB(50, 40, 70)
    For j = 0 To NPEG - 1
        With WS.Cells(SECRET_ROW, PEG_COL + 2 * j)
            .Value = "?"
            .Font.Name = "Arial"
            .Font.Bold = True
            .Font.Size = 14
            .Font.Color = RGB(180, 170, 210)
        End With
    Next j
    With WS.Cells(SECRET_ROW, FB_COL)
        .Value = "secret"
        .HorizontalAlignment = xlLeft
        .Font.Color = RGB(150, 140, 180)
    End With

    ' Plateau des essais
    For i = 0 To NTRY - 1
        row = FIRST_ROW + 2 * i
        WS.Cells(row, NUM_COL).Value = CStr(i + 1)
        WS.Cells(row, NUM_COL).Font.Color = RGB(130, 130, 160)
        With WS.Cells(row, MARK_COL)
            .Font.Name = "Wingdings"
            .Font.Size = 14
            .Font.Color = RGB(255, 210, 60)
        End With
        For j = 0 To NPEG - 1
            DrawPeg row, j, 0
        Next j
        WS.Range(WS.Cells(row, FB_COL), WS.Cells(row, FB_COL + NPEG - 1)).Interior.Color = cBoard
    Next i

    ' Palette
    For k = 1 To NCOL
        With WS.Cells(PAL_ROW, PEG_COL + 2 * (k - 1))
            .Interior.Color = cBoard
            .Font.Name = "Wingdings"
            .Font.Size = 18
            .Font.Color = PegColor(k)
            .Value = "l"
        End With
        With WS.Cells(PAL_ROW + 1, PEG_COL + 2 * (k - 1))
            .Value = CStr(k)
            .Font.Bold = True
            .Font.Color = RGB(170, 170, 200)
        End With
    Next k

    ' Boutons
    WS.Range(WS.Cells(BTN_ROW, PEG_COL), WS.Cells(BTN_ROW, PEG_COL + 3)).Interior.Color = cBtn
    WS.Range(WS.Cells(BTN_ROW, PEG_COL), WS.Cells(BTN_ROW, PEG_COL + 3)).Merge
    WS.Cells(BTN_ROW, PEG_COL).Value = "Effacer"
    WS.Range(WS.Cells(BTN_ROW, PEG_COL + 5), WS.Cells(BTN_ROW, PEG_COL + 8)).Interior.Color = RGB(40, 120, 70)
    WS.Range(WS.Cells(BTN_ROW, PEG_COL + 5), WS.Cells(BTN_ROW, PEG_COL + 8)).Merge
    WS.Cells(BTN_ROW, PEG_COL + 5).Value = "Valider"
    WS.Rows(BTN_ROW).Font.Bold = True
    WS.Rows(BTN_ROW).RowHeight = 22

    ' Légende et aide (à droite)
    HelpLine 7, "Rouge : bonne couleur, bonne place", RGB(235, 90, 90)
    HelpLine 8, "Blanc : bonne couleur, mauvaise place", RGB(240, 240, 240)
    HelpLine 11, "1 à 6 ou clic : ajouter une couleur", RGB(150, 150, 180)
    HelpLine 12, "Retour arrière : effacer", RGB(150, 150, 180)
    HelpLine 13, "Entrée : valider", RGB(150, 150, 180)
    HelpLine 14, "Echap : quitter", RGB(150, 150, 180)
    best = LoadRecord("MastermindRecord")
    If best > 0 Then HelpLine 17, "Record : " & best & " essai(s)", RGB(255, 200, 60)

    With WS.Cells(MSG_ROW, NUM_COL)
        .HorizontalAlignment = xlLeft
        .Font.Bold = True
    End With

    WS.Cells(1, 1).Select
    WS.ScrollArea = "A1"
    Application.ScreenUpdating = True
End Sub

Private Sub HelpLine(ByVal r As Long, ByVal txt As String, ByVal col As Long)
    With WS.Cells(r, FB_COL + NPEG + 2)
        .Value = txt
        .HorizontalAlignment = xlLeft
        .Font.Size = 9
        .Font.Color = col
    End With
End Sub

Private Sub ShowMsg(ByVal txt As String, ByVal col As Long)
    With WS.Cells(MSG_ROW, NUM_COL)
        .Value = txt
        .Font.Color = col
    End With
End Sub

Private Sub CreateSheet()
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Set wb = ThisWorkbook

    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Mastermind").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set WS = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    WS.Name = "Mastermind"
    WS.Activate
    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .Zoom = 100
        .ScrollRow = 1
        .ScrollColumn = 1
    End With
End Sub

Private Sub InitColors()
    PegColor(1) = RGB(230, 40, 40)      ' rouge
    PegColor(2) = RGB(40, 200, 70)      ' vert
    PegColor(3) = RGB(40, 110, 240)     ' bleu
    PegColor(4) = RGB(250, 225, 30)     ' jaune
    PegColor(5) = RGB(250, 140, 20)     ' orange
    PegColor(6) = RGB(175, 70, 230)     ' violet
    cBg = RGB(30, 26, 40)
    cBoard = RGB(52, 44, 66)
    cActive = RGB(80, 68, 105)
    cHole = RGB(110, 100, 135)
    cBtn = RGB(90, 70, 120)
End Sub

'===============================================================================
'  CLAVIER / SOURIS
'===============================================================================
Private Function KeyDown(ByVal vk As Long) As Boolean
    KeyDown = (GetAsyncKeyState(vk) And &H8000) <> 0
End Function

Private Function Pressed(ByVal vk As Long) As Boolean
    Dim d As Boolean
    d = KeyDown(vk)
    Pressed = d And Not PrevKey(vk)
    PrevKey(vk) = d
End Function

Private Sub ResetKeys()
    Dim k As Long
    For k = 1 To 254
        PrevKey(k) = KeyDown(k)
    Next k
End Sub

Private Function CellUnderMouse() As Range
    Dim pt As POINTAPI, o As Object
    GetCursorPos pt
    On Error Resume Next
    Set o = ActiveWindow.RangeFromPoint(pt.X, pt.Y)
    If Not o Is Nothing Then
        If TypeName(o) = "Range" Then Set CellUnderMouse = o
    End If
End Function

'===============================================================================
'  RECORD (nom caché dans le classeur)
'===============================================================================
Private Function LoadRecord(ByVal nm As String) As Long
    On Error Resume Next
    LoadRecord = CLng(Mid$(WS.Parent.Names(nm).RefersTo, 2))
End Function

Private Sub SaveRecord(ByVal nm As String, ByVal v As Long)
    On Error Resume Next
    WS.Parent.Names(nm).Delete
    WS.Parent.Names.Add Name:=nm, RefersTo:="=" & v, Visible:=False
End Sub
