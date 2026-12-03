Attribute VB_Name = "modTetris"
'===============================================================================
'  TETRIS pour Excel (VBA) - fonctionne dans un classeur .xlsb / .xlsm
'
'  Lancement : Alt+F8 -> "Tetris" -> Exécuter
'  La macro crée (ou recrée) une feuille "Tetris" et le jeu démarre dessus.
'
'  Commandes :
'     Flèche gauche / droite : déplacer
'     Flèche haut  ou  X     : rotation horaire
'     Z  ou  W               : rotation anti-horaire (QWERTY / AZERTY)
'     Flèche bas             : descente rapide (+1 pt / ligne)
'     Espace                 : chute immédiate (+2 pts / ligne)
'     P                      : pause
'     Echap                  : quitter
'
'  Windows uniquement (utilise l'API user32 / kernel32), Excel 32 ou 64 bits.
'===============================================================================
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'--- Dimensions et position du plateau sur la feuille --------------------------
Private Const BW As Long = 10            ' largeur du plateau
Private Const BH As Long = 20            ' hauteur du plateau
Private Const TOP_ROW As Long = 3        ' ligne Excel de la 1re ligne du plateau
Private Const LEFT_COL As Long = 3       ' colonne Excel de la 1re colonne du plateau
Private Const PANEL_COL As Long = 16     ' colonne du panneau d'informations

'--- Réglages de jeu ------------------------------------------------------------
Private Const DAS_MS As Long = 170       ' délai avant répétition gauche/droite
Private Const ARR_MS As Long = 45        ' vitesse de répétition gauche/droite
Private Const SOFT_MS As Long = 35       ' vitesse de la descente rapide
Private Const LOCK_MS As Long = 450      ' délai avant verrouillage d'une pièce posée
Private Const MAX_LOCK_RESETS As Long = 15

'--- Codes des touches ----------------------------------------------------------
Private Const VK_RETURN As Long = &HD
Private Const VK_ESCAPE As Long = &H1B
Private Const VK_SPACE As Long = &H20
Private Const VK_LEFT As Long = &H25
Private Const VK_UP As Long = &H26
Private Const VK_RIGHT As Long = &H27
Private Const VK_DOWN As Long = &H28
Private Const VK_P As Long = &H50
Private Const VK_W As Long = &H57
Private Const VK_X As Long = &H58
Private Const VK_Z As Long = &H5A

'--- Couleurs (index 0 = vide, 1..7 = pièces, 8 = fantôme, 9 = game over) ------
Private Const C_EMPTY As Long = 0
Private Const C_GHOST As Long = 8
Private Const C_DEAD As Long = 9
Private Pal(0 To 9) As Long
Private BgColor As Long
Private FrameColor As Long

'--- Etat du jeu ----------------------------------------------------------------
Private WS As Worksheet
Private Board(0 To BH - 1, 0 To BW - 1) As Long   ' 0 = vide, sinon type de pièce
Private Disp(0 To BH - 1, 0 To BW - 1) As Long    ' couleur actuellement affichée
Private Shp(1 To 7, 0 To 3, 0 To 3, 0 To 1) As Long ' pièce, rotation, bloc, (ligne, col)

Private CurP As Long, CurR As Long, CurX As Long, CurY As Long
Private NextP As Long
Private Bag(0 To 6) As Long
Private BagPos As Long

Private Score As Long, LinesDone As Long, Level As Long, HighScore As Long
Private Dead As Boolean

Private PrevKey(0 To 255) As Boolean

'===============================================================================
'  POINT D'ENTREE
'===============================================================================
Public Sub Tetris()
    Dim quitGame As Boolean

    On Error GoTo Fin

    InitColors
    InitShapes
    SetupSheet
    Randomize

    ' Excel ignore le clavier/souris pendant la partie : les flèches ne
    ' déplacent plus la sélection, Echap n'interrompt plus la macro.
    Application.EnableCancelKey = xlDisabled
    Application.Interactive = False
    On Error Resume Next
    AppActivate Application.Caption
    On Error GoTo Fin

    Do
        quitGame = PlayGame()
        If quitGame Then Exit Do
        quitGame = WaitAfterGameOver()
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
        WS.Cells(BH + TOP_ROW + 2, LEFT_COL).Select
        On Error GoTo 0
    End If
    If errNum <> 0 Then
        MsgBox "Erreur " & errNum & " : " & errDesc, vbExclamation, "Tetris"
    End If
End Sub

'===============================================================================
'  BOUCLE DE JEU
'  Renvoie True si le joueur a quitté (Echap), False si game over.
'===============================================================================
Private Function PlayGame() As Boolean
    Dim r As Long, c As Long
    Dim nowT As Long, lastFall As Long, interval As Long
    Dim landT As Long, lockResets As Long
    Dim paused As Boolean, softDrop As Boolean, moved As Boolean
    Dim heldL As Boolean, heldR As Boolean, tL As Long, tR As Long
    Dim dist As Long

    Erase Board
    For r = 0 To BH - 1
        For c = 0 To BW - 1
            Disp(r, c) = -1
        Next c
    Next r
    Score = 0: LinesDone = 0: Level = 1
    Dead = False
    BagPos = 7
    NextP = NextFromBag()
    ShowMsg ""
    ResetKeys

    If Not SpawnPiece() Then GoTo GameOver
    UpdateStats
    Render

    lastFall = GetTickCount()
    Do
        DoEvents
        nowT = GetTickCount()
        moved = False

        If Pressed(VK_ESCAPE) Then
            PlayGame = True
            Exit Function
        End If

        If Pressed(VK_P) Then
            paused = Not paused
            ShowMsg IIf(paused, "PAUSE  (P pour reprendre)", "")
            lastFall = nowT
            If landT <> 0 Then landT = nowT
        End If

        If Not paused Then
            '--- Rotations --------------------------------------------------
            If Pressed(VK_UP) Or Pressed(VK_X) Then
                If TryRotate(1) Then moved = True
            End If
            If Pressed(VK_Z) Or Pressed(VK_W) Then
                If TryRotate(3) Then moved = True
            End If

            '--- Gauche (avec répétition automatique) -----------------------
            If KeyDown(VK_LEFT) Then
                If Not heldL Then
                    heldL = True: tL = nowT + DAS_MS
                    If TryMove(-1, 0) Then moved = True
                ElseIf nowT >= tL Then
                    tL = nowT + ARR_MS
                    If TryMove(-1, 0) Then moved = True
                End If
            Else
                heldL = False
            End If

            '--- Droite -----------------------------------------------------
            If KeyDown(VK_RIGHT) Then
                If Not heldR Then
                    heldR = True: tR = nowT + DAS_MS
                    If TryMove(1, 0) Then moved = True
                ElseIf nowT >= tR Then
                    tR = nowT + ARR_MS
                    If TryMove(1, 0) Then moved = True
                End If
            Else
                heldR = False
            End If

            ' Un mouvement pendant que la pièce est posée repousse le verrouillage
            If moved And landT <> 0 And lockResets < MAX_LOCK_RESETS Then
                landT = nowT
                lockResets = lockResets + 1
            End If

            '--- Chute immédiate --------------------------------------------
            If Pressed(VK_SPACE) Then
                dist = 0
                Do While Fits(CurP, CurR, CurX, CurY + 1)
                    CurY = CurY + 1
                    dist = dist + 1
                Loop
                Score = Score + 2 * dist
                If Not LockPiece() Then GoTo GameOver
                landT = 0: lockResets = 0
                lastFall = nowT
                UpdateStats
            Else
                '--- Gravité / descente rapide ------------------------------
                interval = GravityMs(Level)
                softDrop = KeyDown(VK_DOWN)
                If softDrop And interval > SOFT_MS Then interval = SOFT_MS

                If nowT - lastFall >= interval Then
                    lastFall = nowT
                    If Fits(CurP, CurR, CurX, CurY + 1) Then
                        CurY = CurY + 1
                        landT = 0
                        If softDrop Then Score = Score + 1: UpdateStats
                    ElseIf landT = 0 Then
                        landT = nowT
                    End If
                End If

                '--- Verrouillage -------------------------------------------
                If landT <> 0 Then
                    If Fits(CurP, CurR, CurX, CurY + 1) Then
                        landT = 0                 ' la pièce a glissé dans le vide
                    ElseIf nowT - landT >= LOCK_MS Then
                        If Not LockPiece() Then GoTo GameOver
                        landT = 0: lockResets = 0
                        lastFall = nowT
                        UpdateStats
                    End If
                End If
            End If

            Render
        End If

        Sleep 5
    Loop

GameOver:
    Dead = True
    Render
    If Score > HighScore Then
        HighScore = Score
        SaveHighScore HighScore
    End If
    UpdateStats
    ShowMsg "GAME OVER  -  Entrée : rejouer   Echap : quitter"
    PlayGame = False
End Function

' Attend Entrée (rejouer -> False) ou Echap (quitter -> True)
Private Function WaitAfterGameOver() As Boolean
    ResetKeys
    Do
        DoEvents
        If Pressed(VK_ESCAPE) Then WaitAfterGameOver = True: Exit Function
        If Pressed(VK_RETURN) Or Pressed(VK_SPACE) Then WaitAfterGameOver = False: Exit Function
        Sleep 20
    Loop
End Function

'===============================================================================
'  LOGIQUE DES PIECES
'===============================================================================
Private Function Fits(ByVal p As Long, ByVal rot As Long, ByVal x As Long, ByVal y As Long) As Boolean
    Dim b As Long, r As Long, c As Long
    For b = 0 To 3
        r = y + Shp(p, rot, b, 0)
        c = x + Shp(p, rot, b, 1)
        If c < 0 Or c >= BW Or r >= BH Then Exit Function
        If r >= 0 Then
            If Board(r, c) <> 0 Then Exit Function
        End If
    Next b
    Fits = True
End Function

Private Function TryMove(ByVal dx As Long, ByVal dy As Long) As Boolean
    If Fits(CurP, CurR, CurX + dx, CurY + dy) Then
        CurX = CurX + dx
        CurY = CurY + dy
        TryMove = True
    End If
End Function

' dir = 1 : horaire, dir = 3 : anti-horaire. Essaie quelques décalages ("wall kicks").
Private Function TryRotate(ByVal dir As Long) As Boolean
    Dim newR As Long, i As Long
    Dim kx As Variant, ky As Variant
    If CurP = 2 Then Exit Function          ' le carré ne tourne pas
    newR = (CurR + dir) Mod 4
    kx = Array(0, -1, 1, -2, 2, 0, -1, 1)
    ky = Array(0, 0, 0, 0, 0, -1, -1, -1)
    For i = 0 To UBound(kx)
        If Fits(CurP, newR, CurX + kx(i), CurY + ky(i)) Then
            CurR = newR
            CurX = CurX + kx(i)
            CurY = CurY + ky(i)
            TryRotate = True
            Exit Function
        End If
    Next i
End Function

' Fait apparaître la pièce suivante. False si elle ne peut pas apparaître (game over).
Private Function SpawnPiece() As Boolean
    CurP = NextP
    NextP = NextFromBag()
    CurR = 0
    CurX = (BW - 4) \ 2 + IIf(CurP = 2, 1, 0)
    CurY = IIf(CurP = 1, -1, 0)
    DrawNext
    SpawnPiece = Fits(CurP, CurR, CurX, CurY)
End Function

' Pose la pièce courante, efface les lignes, fait apparaître la suivante.
Private Function LockPiece() As Boolean
    Dim b As Long, r As Long, c As Long, n As Long
    Dim pts As Variant

    For b = 0 To 3
        r = CurY + Shp(CurP, CurR, b, 0)
        c = CurX + Shp(CurP, CurR, b, 1)
        If r < 0 Then Exit Function          ' dépasse en haut : perdu
        Board(r, c) = CurP
    Next b

    n = ClearLines()
    If n > 0 Then
        pts = Array(0, 100, 300, 500, 800)
        Score = Score + pts(n) * Level
        LinesDone = LinesDone + n
        Level = LinesDone \ 10 + 1
    End If

    LockPiece = SpawnPiece()
End Function

Private Function ClearLines() As Long
    Dim r As Long, c As Long, dst As Long, n As Long
    Dim full(0 To BH - 1) As Boolean
    Dim isFull As Boolean

    For r = 0 To BH - 1
        isFull = True
        For c = 0 To BW - 1
            If Board(r, c) = 0 Then isFull = False: Exit For
        Next c
        If isFull Then full(r) = True: n = n + 1
    Next r
    If n = 0 Then Exit Function

    ' Petit flash blanc sur les lignes complètes
    CurP = 0
    Render
    For r = 0 To BH - 1
        If full(r) Then
            For c = 0 To BW - 1
                Paint r, c, RGB(255, 255, 255)
            Next c
        End If
    Next r
    DoEvents
    Sleep 120

    ' Compactage du plateau
    dst = BH - 1
    For r = BH - 1 To 0 Step -1
        If Not full(r) Then
            If dst <> r Then
                For c = 0 To BW - 1
                    Board(dst, c) = Board(r, c)
                Next c
            End If
            dst = dst - 1
        End If
    Next r
    For r = dst To 0 Step -1
        For c = 0 To BW - 1
            Board(r, c) = 0
        Next c
    Next r

    ClearLines = n
End Function

' Distribution "sac de 7" : chaque pièce sort une fois tous les 7 tirages.
Private Function NextFromBag() As Long
    Dim i As Long, j As Long, t As Long
    If BagPos >= 7 Then
        For i = 0 To 6: Bag(i) = i + 1: Next i
        For i = 6 To 1 Step -1
            j = Int(Rnd() * (i + 1))
            t = Bag(i): Bag(i) = Bag(j): Bag(j) = t
        Next i
        BagPos = 0
    End If
    NextFromBag = Bag(BagPos)
    BagPos = BagPos + 1
End Function

Private Function GravityMs(ByVal lvl As Long) As Long
    Dim t As Variant
    t = Array(800, 717, 633, 550, 467, 383, 300, 217, 133, 100, _
              83, 83, 83, 67, 67, 67, 50, 50, 50, 33)
    If lvl < 1 Then lvl = 1
    If lvl > 20 Then lvl = 20
    GravityMs = t(lvl - 1)
End Function

'===============================================================================
'  AFFICHAGE
'===============================================================================
Private Sub Render()
    Dim tgt(0 To BH - 1, 0 To BW - 1) As Long
    Dim r As Long, c As Long, b As Long, gy As Long, changes As Long

    For r = 0 To BH - 1
        For c = 0 To BW - 1
            If Board(r, c) = 0 Then
                tgt(r, c) = Pal(C_EMPTY)
            ElseIf Dead Then
                tgt(r, c) = Pal(C_DEAD)
            Else
                tgt(r, c) = Pal(Board(r, c))
            End If
        Next c
    Next r

    If CurP > 0 And Not Dead Then
        ' Fantôme (position d'atterrissage)
        gy = CurY
        Do While Fits(CurP, CurR, CurX, gy + 1)
            gy = gy + 1
        Loop
        For b = 0 To 3
            r = gy + Shp(CurP, CurR, b, 0)
            c = CurX + Shp(CurP, CurR, b, 1)
            If r >= 0 Then tgt(r, c) = Pal(C_GHOST)
        Next b
        ' Pièce courante
        For b = 0 To 3
            r = CurY + Shp(CurP, CurR, b, 0)
            c = CurX + Shp(CurP, CurR, b, 1)
            If r >= 0 Then tgt(r, c) = Pal(CurP)
        Next b
    End If

    For r = 0 To BH - 1
        For c = 0 To BW - 1
            If tgt(r, c) <> Disp(r, c) Then changes = changes + 1
        Next c
    Next r
    If changes = 0 Then Exit Sub

    ' Beaucoup de cellules à repeindre (ligne effacée...) : on bloque l'écran
    If changes > 16 Then Application.ScreenUpdating = False
    For r = 0 To BH - 1
        For c = 0 To BW - 1
            Paint r, c, tgt(r, c)
        Next c
    Next r
    If changes > 16 Then Application.ScreenUpdating = True
End Sub

Private Sub Paint(ByVal r As Long, ByVal c As Long, ByVal col As Long)
    If Disp(r, c) <> col Then
        WS.Cells(TOP_ROW + r, LEFT_COL + c).Interior.Color = col
        Disp(r, c) = col
    End If
End Sub

' Aperçu de la pièce suivante (zone 4 x 2)
Private Sub DrawNext()
    Dim r As Long, c As Long, b As Long, minR As Long, offC As Long
    With WS.Range(WS.Cells(5, PANEL_COL), WS.Cells(6, PANEL_COL + 3))
        .Interior.Color = Pal(C_EMPTY)
    End With
    If NextP = 0 Then Exit Sub
    minR = 99
    For b = 0 To 3
        If Shp(NextP, 0, b, 0) < minR Then minR = Shp(NextP, 0, b, 0)
    Next b
    offC = IIf(NextP = 2, 1, 0)
    For b = 0 To 3
        r = Shp(NextP, 0, b, 0) - minR
        c = Shp(NextP, 0, b, 1) + offC
        If c > 3 Then c = 3
        WS.Cells(5 + r, PANEL_COL + c).Interior.Color = Pal(NextP)
    Next b
End Sub

Private Sub UpdateStats()
    WS.Cells(10, PANEL_COL).Value = CStr(Score)
    WS.Cells(13, PANEL_COL).Value = CStr(LinesDone)
    WS.Cells(16, PANEL_COL).Value = CStr(Level)
    WS.Cells(19, PANEL_COL).Value = CStr(IIf(Score > HighScore, Score, HighScore))
End Sub

Private Sub ShowMsg(ByVal txt As String)
    WS.Cells(1, PANEL_COL).Value = txt
End Sub

'===============================================================================
'  PREPARATION DE LA FEUILLE
'===============================================================================
Private Sub SetupSheet()
    Dim wb As Workbook
    Dim r As Long, c As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Set wb = ThisWorkbook

    Application.ScreenUpdating = False

    ' Supprime l'ancienne feuille Tetris si elle existe, puis en crée une neuve
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Tetris").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set WS = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    WS.Name = "Tetris"
    WS.Activate

    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .Zoom = 100
        .ScrollRow = 1
        .ScrollColumn = 1
    End With

    With WS.Range("A1:AD40")
        .Interior.Color = BgColor
        .Font.Name = "Consolas"
        .Font.Size = 10
        .Font.Color = RGB(220, 220, 235)
        .NumberFormat = "@"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    WS.Columns("A:AD").ColumnWidth = 2.14     ' ~20 pixels
    WS.Rows("1:40").RowHeight = 15            ' ~20 pixels -> cases carrées

    ' Cadre autour du plateau
    For r = TOP_ROW - 1 To TOP_ROW + BH
        WS.Cells(r, LEFT_COL - 1).Interior.Color = FrameColor
        WS.Cells(r, LEFT_COL + BW).Interior.Color = FrameColor
    Next r
    For c = LEFT_COL - 1 To LEFT_COL + BW
        WS.Cells(TOP_ROW - 1, c).Interior.Color = FrameColor
        WS.Cells(TOP_ROW + BH, c).Interior.Color = FrameColor
    Next c
    WS.Range(WS.Cells(TOP_ROW, LEFT_COL), WS.Cells(TOP_ROW + BH - 1, LEFT_COL + BW - 1)).Interior.Color = Pal(C_EMPTY)

    ' Titre
    With WS.Cells(1, LEFT_COL)
        .Value = "T E T R I S"
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(0, 240, 240)
    End With

    ' Ligne de message (pause / game over)
    With WS.Cells(1, PANEL_COL)
        .Font.Bold = True
        .Font.Color = RGB(255, 220, 0)
    End With

    ' Panneau d'informations
    PanelLabel 4, "SUIVANT"
    PanelLabel 9, "SCORE"
    PanelLabel 12, "LIGNES"
    PanelLabel 15, "NIVEAU"
    PanelLabel 18, "RECORD"
    For r = 10 To 19 Step 3
        WS.Cells(r, PANEL_COL).Font.Size = 12
        WS.Cells(r, PANEL_COL).Font.Bold = True
        WS.Cells(r, PANEL_COL).Font.Color = RGB(255, 255, 255)
    Next r

    ' Aide
    HelpLine 22, "Gauche/Droite : déplacer"
    HelpLine 23, "Haut ou X     : rotation"
    HelpLine 24, "Z ou W        : rotation inverse"
    HelpLine 25, "Bas           : descente rapide"
    HelpLine 26, "Espace        : chute immédiate"
    HelpLine 27, "P : pause     Echap : quitter"

    HighScore = LoadHighScore()

    WS.Cells(1, 1).Select
    WS.ScrollArea = "A1"          ' empêche tout défilement pendant la partie

    Application.ScreenUpdating = True
End Sub

Private Sub PanelLabel(ByVal r As Long, ByVal txt As String)
    With WS.Cells(r, PANEL_COL)
        .Value = txt
        .Font.Color = RGB(140, 140, 170)
        .Font.Bold = True
    End With
End Sub

Private Sub HelpLine(ByVal r As Long, ByVal txt As String)
    With WS.Cells(r, PANEL_COL)
        .Value = txt
        .Font.Size = 9
        .Font.Color = RGB(120, 120, 150)
    End With
End Sub

Private Sub InitColors()
    BgColor = RGB(12, 12, 22)
    FrameColor = RGB(85, 85, 110)
    Pal(C_EMPTY) = RGB(24, 24, 38)
    Pal(1) = RGB(0, 230, 240)     ' I  cyan
    Pal(2) = RGB(245, 220, 0)     ' O  jaune
    Pal(3) = RGB(170, 60, 240)    ' T  violet
    Pal(4) = RGB(40, 210, 60)     ' S  vert
    Pal(5) = RGB(235, 40, 50)     ' Z  rouge
    Pal(6) = RGB(40, 90, 245)     ' J  bleu
    Pal(7) = RGB(245, 150, 20)    ' L  orange
    Pal(C_GHOST) = RGB(62, 62, 85)
    Pal(C_DEAD) = RGB(95, 95, 105)
End Sub

' Définit les 7 pièces (rotation 0) puis calcule les 3 autres rotations.
' Coordonnées "ligne,colonne" dans une boîte de taille n x n.
Private Sub InitShapes()
    Dim base As Variant, sizes As Variant
    Dim p As Long, rot As Long, b As Long, n As Long
    Dim parts() As String, rc() As String
    Dim rr As Long, cc As Long

    base = Array("", _
        "1,0;1,1;1,2;1,3", _
        "0,0;0,1;1,0;1,1", _
        "0,1;1,0;1,1;1,2", _
        "0,1;0,2;1,0;1,1", _
        "0,0;0,1;1,1;1,2", _
        "0,0;1,0;1,1;1,2", _
        "0,2;1,0;1,1;1,2")
    sizes = Array(0, 4, 2, 3, 3, 3, 3, 3)

    For p = 1 To 7
        n = sizes(p)
        parts = Split(base(p), ";")
        For b = 0 To 3
            rc = Split(parts(b), ",")
            Shp(p, 0, b, 0) = CLng(rc(0))
            Shp(p, 0, b, 1) = CLng(rc(1))
        Next b
        For rot = 1 To 3
            For b = 0 To 3
                rr = Shp(p, rot - 1, b, 0)
                cc = Shp(p, rot - 1, b, 1)
                Shp(p, rot, b, 0) = cc              ' rotation horaire :
                Shp(p, rot, b, 1) = n - 1 - rr      ' (l, c) -> (c, n-1-l)
            Next b
        Next rot
    Next p
End Sub

'===============================================================================
'  CLAVIER
'===============================================================================
Private Function KeyDown(ByVal vk As Long) As Boolean
    KeyDown = (GetAsyncKeyState(vk) And &H8000) <> 0
End Function

' Vrai uniquement au moment où la touche est enfoncée (front montant)
Private Function Pressed(ByVal vk As Long) As Boolean
    Dim d As Boolean
    d = KeyDown(vk)
    Pressed = d And Not PrevKey(vk)
    PrevKey(vk) = d
End Function

Private Sub ResetKeys()
    Dim k As Variant
    For Each k In Array(VK_RETURN, VK_ESCAPE, VK_SPACE, VK_LEFT, VK_UP, VK_RIGHT, _
                        VK_DOWN, VK_P, VK_W, VK_X, VK_Z)
        PrevKey(k) = KeyDown(k)
    Next k
End Sub

'===============================================================================
'  MEILLEUR SCORE (stocké dans un nom caché du classeur)
'===============================================================================
Private Function LoadHighScore() As Long
    On Error Resume Next
    LoadHighScore = CLng(Mid$(WS.Parent.Names("TetrisRecord").RefersTo, 2))
End Function

Private Sub SaveHighScore(ByVal v As Long)
    On Error Resume Next
    WS.Parent.Names("TetrisRecord").Delete
    WS.Parent.Names.Add Name:="TetrisRecord", RefersTo:="=" & v, Visible:=False
End Sub
