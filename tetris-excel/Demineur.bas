Attribute VB_Name = "modDemineur"
'===============================================================================
'  DEMINEUR pour Excel (VBA) - classeur .xlsb / .xlsm
'
'  Lancement : Alt+F8 -> "Demineur" -> Exécuter
'  La macro crée (ou recrée) une feuille "Demineur" et le jeu démarre dessus.
'
'  Souris :
'     Clic gauche   : découvrir une case
'                     (sur un chiffre : découvre les voisines si le bon
'                      nombre de drapeaux est posé autour)
'     Clic droit    : poser / enlever un drapeau
'  Clavier :
'     Flèches       : déplacer le curseur
'     Espace/Entrée : découvrir      F : drapeau
'     N : changer de niveau          Echap : quitter
'
'  La première case découverte n'est jamais une mine.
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
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'--- Disposition ----------------------------------------------------------------
Private Const TOP_ROW As Long = 5        ' 1re ligne de la grille
Private Const LEFT_COL As Long = 2       ' 1re colonne de la grille
Private Const BTN_ROW As Long = 2        ' ligne des boutons
Private Const INFO_ROW As Long = 3       ' ligne mines / temps

'--- Touches --------------------------------------------------------------------
Private Const VK_LBUTTON As Long = &H1
Private Const VK_RBUTTON As Long = &H2
Private Const VK_MBUTTON As Long = &H4
Private Const VK_RETURN As Long = &HD
Private Const VK_ESCAPE As Long = &H1B
Private Const VK_SPACE As Long = &H20
Private Const VK_LEFT As Long = &H25
Private Const VK_UP As Long = &H26
Private Const VK_RIGHT As Long = &H27
Private Const VK_DOWN As Long = &H28
Private Const VK_F As Long = &H46
Private Const VK_N As Long = &H4E

'--- Codes d'affichage d'une case -----------------------------------------------
'  -1 cachée, -2 drapeau, 0..8 découverte, 9 mine, 10 mine explosée, 11 drapeau faux
Private Const D_HIDDEN As Long = -1
Private Const D_FLAG As Long = -2
Private Const D_MINE As Long = 9
Private Const D_BOOM As Long = 10
Private Const D_WRONG As Long = 11

'--- Couleurs -------------------------------------------------------------------
Private cBg As Long, cHidden As Long, cOpen As Long, cGrid As Long
Private cBtn As Long, cCursor As Long, cBoom As Long
Private NumColor(1 To 8) As Long

'--- Etat -----------------------------------------------------------------------
Private WS As Worksheet
Private GW As Long, GH As Long, NMines As Long, Lvl As Long
Private Mine() As Boolean
Private Adj() As Long
Private State() As Long          ' 0 cachée, 1 découverte, 2 drapeau
Private DispCode() As Long
Private Placed As Boolean, GameEnded As Boolean, Won As Boolean
Private Revealed As Long, Flags As Long, StartT As Long
Private CurX As Long, CurY As Long, PrevCurX As Long, PrevCurY As Long
Private BoomX As Long, BoomY As Long
Private PrevKey(0 To 255) As Boolean
Private RHeld(0 To 3) As Boolean, RNext(0 To 3) As Long

'===============================================================================
'  POINT D'ENTREE
'===============================================================================
Public Sub Demineur()
    Dim action As Long

    On Error GoTo Fin

    InitColors
    CreateSheet
    Randomize

    Application.EnableCancelKey = xlDisabled
    Application.Interactive = False
    On Error Resume Next
    AppActivate Application.Caption
    On Error GoTo Fin

    Lvl = ChooseLevel()
    Do While Lvl > 0
        action = PlayGame()            ' 0 quitter, 1 rejouer, 2 changer de niveau
        If action = 0 Then Exit Do
        If action = 2 Then Lvl = ChooseLevel()
    Loop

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
        MsgBox "Erreur " & errNum & " : " & errDesc, vbExclamation, "Démineur"
    End If
End Sub

'===============================================================================
'  MENU DE CHOIX DU NIVEAU  (renvoie 1..3, ou 0 pour quitter)
'===============================================================================
Private Function ChooseLevel() As Long
    Dim c As Range, k As Long, r As Long

    ClearSheet
    Title "DÉMINEUR"
    WS.Cells(3, 2).Value = "Choisis un niveau (touche 1, 2, 3 ou clic) :"

    MenuLine 5, "1 - Débutant          9 x 9      10 mines", 1
    MenuLine 7, "2 - Intermédiaire    16 x 16     40 mines", 2
    MenuLine 9, "3 - Expert           30 x 16     99 mines", 3
    WS.Cells(12, 2).Value = "Echap : quitter"
    WS.Cells(12, 2).Font.Color = RGB(140, 140, 165)

    ResetKeys
    Do
        DoEvents
        If Pressed(VK_ESCAPE) Then ChooseLevel = 0: Exit Function
        For k = 1 To 3
            If Pressed(&H30 + k) Or Pressed(&H60 + k) Then ChooseLevel = k: Exit Function
        Next k
        If Pressed(VK_LBUTTON) Then
            Set c = CellUnderMouse()
            If Not c Is Nothing Then
                r = c.Row
                If c.Column >= 2 And c.Column <= 22 Then
                    If r = 5 Then ChooseLevel = 1: Exit Function
                    If r = 7 Then ChooseLevel = 2: Exit Function
                    If r = 9 Then ChooseLevel = 3: Exit Function
                End If
            End If
        End If
        Sleep 15
    Loop
End Function

Private Sub MenuLine(ByVal r As Long, ByVal txt As String, ByVal lv As Long)
    Dim best As Long
    WS.Range(WS.Cells(r, 2), WS.Cells(r, 22)).Interior.Color = cBtn
    WS.Cells(r, 2).Value = "  " & txt
    WS.Cells(r, 2).Font.Bold = True
    best = LoadRecord("DemineurRecord" & lv)
    If best > 0 Then
        WS.Cells(r, 24).Value = "record : " & best & " s"
        WS.Cells(r, 24).Font.Color = RGB(255, 210, 80)
    End If
End Sub

'===============================================================================
'  PARTIE  (renvoie 0 quitter, 1 rejouer, 2 changer de niveau)
'===============================================================================
Private Function PlayGame() As Long
    Dim x As Long, y As Long, nowT As Long, sec As Long, lastSec As Long
    Dim lb As Boolean, rb As Boolean, mb As Boolean
    Dim kEnter As Boolean, kSpace As Boolean, kF As Boolean, kN As Boolean, kEsc As Boolean
    Dim c As Range

    Select Case Lvl
        Case 1: GW = 9: GH = 9: NMines = 10
        Case 2: GW = 16: GH = 16: NMines = 40
        Case Else: GW = 30: GH = 16: NMines = 99
    End Select

    ReDim Mine(0 To GW - 1, 0 To GH - 1)
    ReDim Adj(0 To GW - 1, 0 To GH - 1)
    ReDim State(0 To GW - 1, 0 To GH - 1)
    ReDim DispCode(0 To GW - 1, 0 To GH - 1)
    For y = 0 To GH - 1
        For x = 0 To GW - 1
            DispCode(x, y) = -99
        Next x
    Next y

    Placed = False: GameEnded = False: Won = False
    Revealed = 0: Flags = 0: StartT = 0
    CurX = GW \ 2: CurY = GH \ 2
    PrevCurX = -1: PrevCurY = -1
    lastSec = -1

    LayoutBoard
    RenderAll
    DrawCursor
    UpdateCounters 0
    ResetKeys

    Do
        DoEvents
        nowT = GetTickCount()

        ' Lecture de toutes les touches à chaque tour
        kEsc = Pressed(VK_ESCAPE)
        kN = Pressed(VK_N)
        kEnter = Pressed(VK_RETURN)
        kSpace = Pressed(VK_SPACE)
        kF = Pressed(VK_F)
        lb = Pressed(VK_LBUTTON)
        rb = Pressed(VK_RBUTTON)
        mb = Pressed(VK_MBUTTON)

        If kEsc Then PlayGame = 0: Exit Function
        If kN Then PlayGame = 2: Exit Function

        '--- Souris ---------------------------------------------------------
        If lb Or rb Or mb Then
            Set c = CellUnderMouse()
            If Not c Is Nothing Then
                If c.Row = BTN_ROW And lb Then
                    If c.Column >= LEFT_COL And c.Column <= LEFT_COL + 6 Then PlayGame = 1: Exit Function
                    If c.Column >= LEFT_COL + 8 And c.Column <= LEFT_COL + 11 Then PlayGame = 2: Exit Function
                ElseIf InGrid(c) And Not GameEnded Then
                    MoveCursor c.Column - LEFT_COL, c.Row - TOP_ROW
                    If rb Then
                        ToggleFlag CurX, CurY
                    ElseIf mb Then
                        Chord CurX, CurY
                    Else
                        ClickCell CurX, CurY
                    End If
                End If
            End If
        End If

        If GameEnded Then
            If kEnter Or kSpace Then PlayGame = 1: Exit Function
        Else
            '--- Clavier ----------------------------------------------------
            If RepeatKey(VK_LEFT, 0, nowT) Then MoveCursor CurX - 1, CurY
            If RepeatKey(VK_RIGHT, 1, nowT) Then MoveCursor CurX + 1, CurY
            If RepeatKey(VK_UP, 2, nowT) Then MoveCursor CurX, CurY - 1
            If RepeatKey(VK_DOWN, 3, nowT) Then MoveCursor CurX, CurY + 1
            If kSpace Or kEnter Then ClickCell CurX, CurY
            If kF Then ToggleFlag CurX, CurY

            '--- Chronomètre ------------------------------------------------
            If Placed And Not GameEnded Then
                sec = (nowT - StartT) \ 1000
                If sec <> lastSec Then
                    lastSec = sec
                    UpdateCounters sec
                End If
            End If
        End If

        Sleep 10
    Loop
End Function

'===============================================================================
'  LOGIQUE
'===============================================================================
Private Sub ClickCell(ByVal x As Long, ByVal y As Long)
    If GameEnded Then Exit Sub
    If State(x, y) = 2 Then Exit Sub
    If State(x, y) = 1 Then
        Chord x, y
    Else
        Reveal x, y
    End If
    RenderAll
    CheckWin
End Sub

Private Sub Reveal(ByVal x As Long, ByVal y As Long)
    If GameEnded Then Exit Sub
    If Not Placed Then
        PlaceMines x, y
        Placed = True
        StartT = GetTickCount()
    End If
    If State(x, y) <> 0 Then Exit Sub
    If Mine(x, y) Then
        Lose x, y
    Else
        Flood x, y
    End If
End Sub

' Découverte en cascade des zones vides (pile, sans récursion)
Private Sub Flood(ByVal x0 As Long, ByVal y0 As Long)
    Dim sx() As Long, sy() As Long, n As Long
    Dim cx As Long, cy As Long, dx As Long, dy As Long, nx As Long, ny As Long

    ReDim sx(0 To GW * GH)
    ReDim sy(0 To GW * GH)
    State(x0, y0) = 1
    Revealed = Revealed + 1
    sx(0) = x0: sy(0) = y0: n = 1

    Do While n > 0
        n = n - 1
        cx = sx(n): cy = sy(n)
        If Adj(cx, cy) = 0 Then
            For dy = -1 To 1
                For dx = -1 To 1
                    nx = cx + dx: ny = cy + dy
                    If nx >= 0 And nx < GW And ny >= 0 And ny < GH Then
                        If State(nx, ny) = 0 And Not Mine(nx, ny) Then
                            State(nx, ny) = 1
                            Revealed = Revealed + 1
                            sx(n) = nx: sy(n) = ny: n = n + 1
                        End If
                    End If
                Next dx
            Next dy
        End If
    Loop
End Sub

' Sur un chiffre : si le nombre de drapeaux autour est bon, découvre les voisines
Private Sub Chord(ByVal x As Long, ByVal y As Long)
    Dim dx As Long, dy As Long, nx As Long, ny As Long, f As Long
    If GameEnded Then Exit Sub
    If State(x, y) <> 1 Or Adj(x, y) = 0 Then Exit Sub
    For dy = -1 To 1
        For dx = -1 To 1
            nx = x + dx: ny = y + dy
            If nx >= 0 And nx < GW And ny >= 0 And ny < GH Then
                If State(nx, ny) = 2 Then f = f + 1
            End If
        Next dx
    Next dy
    If f <> Adj(x, y) Then Exit Sub
    For dy = -1 To 1
        For dx = -1 To 1
            nx = x + dx: ny = y + dy
            If nx >= 0 And nx < GW And ny >= 0 And ny < GH Then
                If State(nx, ny) = 0 Then Reveal nx, ny
            End If
        Next dx
    Next dy
    RenderAll
    CheckWin
End Sub

Private Sub ToggleFlag(ByVal x As Long, ByVal y As Long)
    If GameEnded Then Exit Sub
    If State(x, y) = 0 Then
        State(x, y) = 2: Flags = Flags + 1
    ElseIf State(x, y) = 2 Then
        State(x, y) = 0: Flags = Flags - 1
    Else
        Exit Sub
    End If
    RenderCell x, y
    UpdateCounters -1
End Sub

' Place les mines en évitant la première case cliquée et ses voisines
Private Sub PlaceMines(ByVal fx As Long, ByVal fy As Long)
    Dim n As Long, x As Long, y As Long, dx As Long, dy As Long, nx As Long, ny As Long
    Do While n < NMines
        x = Int(Rnd() * GW)
        y = Int(Rnd() * GH)
        If Not Mine(x, y) And (Abs(x - fx) > 1 Or Abs(y - fy) > 1) Then
            Mine(x, y) = True
            n = n + 1
        End If
    Loop
    For y = 0 To GH - 1
        For x = 0 To GW - 1
            n = 0
            For dy = -1 To 1
                For dx = -1 To 1
                    nx = x + dx: ny = y + dy
                    If nx >= 0 And nx < GW And ny >= 0 And ny < GH Then
                        If Mine(nx, ny) Then n = n + 1
                    End If
                Next dx
            Next dy
            Adj(x, y) = n
        Next x
    Next y
End Sub

Private Sub Lose(ByVal x As Long, ByVal y As Long)
    GameEnded = True
    Won = False
    BoomX = x: BoomY = y
    RenderAll
    ShowMsg "BOUM ! Perdu.   Entrée : rejouer   N : niveau   Echap : quitter", RGB(255, 90, 90)
End Sub

Private Sub CheckWin()
    Dim x As Long, y As Long, sec As Long, best As Long, txt As String
    If GameEnded Then Exit Sub
    If Revealed <> GW * GH - NMines Then Exit Sub

    GameEnded = True
    Won = True
    sec = (GetTickCount() - StartT) \ 1000
    For y = 0 To GH - 1
        For x = 0 To GW - 1
            If Mine(x, y) Then State(x, y) = 2
        Next x
    Next y
    Flags = NMines
    RenderAll
    UpdateCounters sec

    txt = "GAGNÉ en " & sec & " s !"
    best = LoadRecord("DemineurRecord" & Lvl)
    If best = 0 Or sec < best Then
        SaveRecord "DemineurRecord" & Lvl, sec
        txt = txt & "  NOUVEAU RECORD !"
    Else
        txt = txt & "  (record : " & best & " s)"
    End If
    ShowMsg txt & "   Entrée : rejouer   N : niveau", RGB(110, 255, 130)
End Sub

'===============================================================================
'  AFFICHAGE
'===============================================================================
Private Function CodeFor(ByVal x As Long, ByVal y As Long) As Long
    Dim s As Long
    s = State(x, y)
    If GameEnded And Not Won Then
        If Mine(x, y) Then
            If x = BoomX And y = BoomY Then
                CodeFor = D_BOOM
            ElseIf s = 2 Then
                CodeFor = D_FLAG
            Else
                CodeFor = D_MINE
            End If
            Exit Function
        ElseIf s = 2 Then
            CodeFor = D_WRONG
            Exit Function
        End If
    End If
    Select Case s
        Case 0: CodeFor = D_HIDDEN
        Case 2: CodeFor = D_FLAG
        Case Else: CodeFor = Adj(x, y)
    End Select
End Function

Private Sub RenderAll()
    Dim x As Long, y As Long, changes As Long
    For y = 0 To GH - 1
        For x = 0 To GW - 1
            If CodeFor(x, y) <> DispCode(x, y) Then changes = changes + 1
        Next x
    Next y
    If changes = 0 Then Exit Sub
    If changes > 8 Then Application.ScreenUpdating = False
    For y = 0 To GH - 1
        For x = 0 To GW - 1
            RenderCell x, y
        Next x
    Next y
    If changes > 8 Then Application.ScreenUpdating = True
End Sub

Private Sub RenderCell(ByVal x As Long, ByVal y As Long)
    Dim code As Long
    code = CodeFor(x, y)
    If code = DispCode(x, y) Then Exit Sub
    DispCode(x, y) = code
    With WS.Cells(TOP_ROW + y, LEFT_COL + x)
        Select Case code
            Case D_HIDDEN
                .Interior.Color = cHidden
                .Value = ""
            Case D_FLAG
                .Interior.Color = cHidden
                .Font.Name = "Wingdings"
                .Font.Color = RGB(220, 20, 30)
                .Value = "P"                      ' drapeau en Wingdings
            Case 0
                .Interior.Color = cOpen
                .Value = ""
            Case 1 To 8
                .Interior.Color = cOpen
                .Font.Name = "Arial"
                .Font.Color = NumColor(code)
                .Value = CStr(code)
            Case D_MINE
                .Interior.Color = cOpen
                .Font.Name = "Wingdings"
                .Font.Color = RGB(0, 0, 0)
                .Value = "M"                      ' bombe en Wingdings
            Case D_BOOM
                .Interior.Color = cBoom
                .Font.Name = "Wingdings"
                .Font.Color = RGB(0, 0, 0)
                .Value = "M"
            Case D_WRONG
                .Interior.Color = cOpen
                .Font.Name = "Arial"
                .Font.Color = RGB(200, 0, 0)
                .Value = "X"
        End Select
    End With
End Sub

Private Sub MoveCursor(ByVal x As Long, ByVal y As Long)
    If x < 0 Then x = 0
    If x > GW - 1 Then x = GW - 1
    If y < 0 Then y = 0
    If y > GH - 1 Then y = GH - 1
    CurX = x: CurY = y
    DrawCursor
End Sub

Private Sub DrawCursor()
    If PrevCurX = CurX And PrevCurY = CurY Then Exit Sub
    If PrevCurX >= 0 Then
        SetBorders WS.Cells(TOP_ROW + PrevCurY, LEFT_COL + PrevCurX), cGrid, xlThin
    End If
    SetBorders WS.Cells(TOP_ROW + CurY, LEFT_COL + CurX), cCursor, xlThick
    PrevCurX = CurX: PrevCurY = CurY
End Sub

Private Sub SetBorders(ByVal rng As Range, ByVal col As Long, ByVal wt As Long)
    Dim e As Variant
    For Each e In Array(xlEdgeLeft, xlEdgeTop, xlEdgeRight, xlEdgeBottom)
        With rng.Borders(e)
            .LineStyle = xlContinuous
            .Weight = wt
            .Color = col
        End With
    Next e
End Sub

Private Sub UpdateCounters(ByVal sec As Long)
    WS.Cells(INFO_ROW, LEFT_COL).Value = "Mines : " & (NMines - Flags)
    If sec >= 0 Then
        If sec > 999 Then sec = 999
        WS.Cells(INFO_ROW, LEFT_COL + 8).Value = "Temps : " & sec
    End If
End Sub

Private Sub ShowMsg(ByVal txt As String, ByVal col As Long)
    With WS.Cells(TOP_ROW + GH + 1, LEFT_COL)
        .Value = txt
        .Font.Color = col
    End With
End Sub

Private Function InGrid(ByVal c As Range) As Boolean
    InGrid = c.Row >= TOP_ROW And c.Row < TOP_ROW + GH And _
             c.Column >= LEFT_COL And c.Column < LEFT_COL + GW
End Function

'===============================================================================
'  FEUILLE
'===============================================================================
Private Sub CreateSheet()
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Set wb = ThisWorkbook

    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Demineur").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set WS = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    WS.Name = "Demineur"
    WS.Activate
    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .Zoom = 100
        .ScrollRow = 1
        .ScrollColumn = 1
    End With
End Sub

Private Sub ClearSheet()
    Application.ScreenUpdating = False
    WS.ScrollArea = ""
    WS.Cells.Clear
    With WS.Range("A1:AN40")
        .Interior.Color = cBg
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Color = RGB(225, 225, 240)
        .NumberFormat = "@"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    WS.Columns("A:AN").ColumnWidth = 2.14     ' ~20 pixels
    WS.Rows("1:40").RowHeight = 15            ' ~20 pixels
    WS.Rows(1).RowHeight = 22
    WS.Cells(1, 1).Select
    WS.ScrollArea = "A1"
    Application.ScreenUpdating = True
End Sub

Private Sub Title(ByVal txt As String)
    With WS.Cells(1, 2)
        .Value = txt
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(120, 200, 255)
    End With
End Sub

Private Sub LayoutBoard()
    Dim g As Range, lvlNames As Variant

    ClearSheet
    Application.ScreenUpdating = False
    lvlNames = Array("", "Débutant", "Intermédiaire", "Expert")
    Title "DÉMINEUR  -  " & lvlNames(Lvl)

    ' Boutons
    WS.Range(WS.Cells(BTN_ROW, LEFT_COL), WS.Cells(BTN_ROW, LEFT_COL + 6)).Interior.Color = cBtn
    WS.Cells(BTN_ROW, LEFT_COL).Value = " Nouvelle partie"
    WS.Range(WS.Cells(BTN_ROW, LEFT_COL + 8), WS.Cells(BTN_ROW, LEFT_COL + 11)).Interior.Color = cBtn
    WS.Cells(BTN_ROW, LEFT_COL + 8).Value = " Niveau"
    WS.Rows(BTN_ROW).Font.Bold = True
    WS.Cells(INFO_ROW, LEFT_COL).Font.Color = RGB(255, 120, 120)
    WS.Cells(INFO_ROW, LEFT_COL + 8).Font.Color = RGB(255, 210, 80)
    WS.Rows(INFO_ROW).Font.Bold = True

    ' Grille
    Set g = WS.Range(WS.Cells(TOP_ROW, LEFT_COL), WS.Cells(TOP_ROW + GH - 1, LEFT_COL + GW - 1))
    With g
        .Interior.Color = cHidden
        .HorizontalAlignment = xlCenter
        .Font.Bold = True
        .Font.Size = 11
    End With
    Dim e As Variant
    For Each e In Array(xlEdgeLeft, xlEdgeTop, xlEdgeRight, xlEdgeBottom, xlInsideVertical, xlInsideHorizontal)
        With g.Borders(e)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = cGrid
        End With
    Next e

    ' Message et aide sous la grille
    WS.Cells(TOP_ROW + GH + 1, LEFT_COL).Font.Bold = True
    HelpLine TOP_ROW + GH + 3, "Clic gauche : découvrir     Clic droit : drapeau"
    HelpLine TOP_ROW + GH + 4, "Clic sur un chiffre : découvre autour si les drapeaux sont posés"
    HelpLine TOP_ROW + GH + 5, "Clavier : flèches, Espace = découvrir, F = drapeau"
    HelpLine TOP_ROW + GH + 6, "N : niveau     Echap : quitter"
    Application.ScreenUpdating = True
End Sub

Private Sub HelpLine(ByVal r As Long, ByVal txt As String)
    With WS.Cells(r, LEFT_COL)
        .Value = txt
        .Font.Size = 9
        .Font.Color = RGB(140, 140, 165)
    End With
End Sub

Private Sub InitColors()
    cBg = RGB(28, 30, 42)
    cHidden = RGB(150, 160, 188)
    cOpen = RGB(224, 228, 236)
    cGrid = RGB(85, 90, 112)
    cBtn = RGB(60, 70, 110)
    cCursor = RGB(255, 200, 0)
    cBoom = RGB(255, 60, 60)
    NumColor(1) = RGB(20, 60, 230)
    NumColor(2) = RGB(20, 140, 40)
    NumColor(3) = RGB(220, 30, 30)
    NumColor(4) = RGB(20, 20, 130)
    NumColor(5) = RGB(130, 20, 20)
    NumColor(6) = RGB(0, 130, 140)
    NumColor(7) = RGB(0, 0, 0)
    NumColor(8) = RGB(110, 110, 110)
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
    For k = 0 To 3
        RHeld(k) = True          ' évite un mouvement si une flèche est déjà enfoncée
        RNext(k) = GetTickCount() + 200
    Next k
End Sub

' Touche avec répétition automatique quand elle reste enfoncée
Private Function RepeatKey(ByVal vk As Long, ByVal i As Long, ByVal nowT As Long) As Boolean
    If KeyDown(vk) Then
        If Not RHeld(i) Then
            RHeld(i) = True
            RNext(i) = nowT + 200
            RepeatKey = True
        ElseIf nowT >= RNext(i) Then
            RNext(i) = nowT + 60
            RepeatKey = True
        End If
    Else
        RHeld(i) = False
    End If
End Function

' Cellule située sous le pointeur de la souris (Nothing si aucune)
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
'  RECORDS (noms cachés dans le classeur)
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
