Attribute VB_Name = "modSpaceInvaders"
'===============================================================================
'  SPACE INVADERS (style) pour Excel (VBA) - classeur .xlsb / .xlsm
'
'  Lancement : Alt+F8 -> "SpaceInvaders" -> Exécuter
'  La macro crée (ou recrée) une feuille "Invaders" et le jeu démarre dessus.
'
'  Commandes :
'     Flèche gauche / droite : déplacer le vaisseau
'     Espace ou flèche haut  : tirer
'     P                      : pause
'     Echap                  : quitter
'
'  Windows uniquement (API user32 / kernel32), Excel 32 ou 64 bits.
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

'--- Terrain --------------------------------------------------------------------
Private Const FW As Long = 33            ' largeur du terrain (cases)
Private Const FH As Long = 26            ' hauteur du terrain (cases)
Private Const TOP_ROW As Long = 3        ' ligne Excel de la 1re ligne du terrain
Private Const LEFT_COL As Long = 3       ' colonne Excel de la 1re colonne du terrain
Private Const PANEL_COL As Long = 39     ' colonne du panneau d'informations
Private Const AR As Long = 5             ' rangées d'aliens
Private Const AC As Long = 8             ' colonnes d'aliens
Private Const SHIELD_ROW As Long = 20    ' ligne du milieu des boucliers
Private Const PLAYER_ROW As Long = 25    ' ligne du bas du vaisseau
Private Const NEB As Long = 3            ' tirs aliens simultanés max

'--- Touches --------------------------------------------------------------------
Private Const VK_RETURN As Long = &HD
Private Const VK_ESCAPE As Long = &H1B
Private Const VK_SPACE As Long = &H20
Private Const VK_LEFT As Long = &H25
Private Const VK_UP As Long = &H26
Private Const VK_RIGHT As Long = &H27
Private Const VK_P As Long = &H50

'--- Couleurs -------------------------------------------------------------------
Private cBg As Long, cFrame As Long, cField As Long
Private cAlien(0 To 2, 0 To 1) As Long
Private cPlayer As Long, cPlayerHit As Long, cShield As Long
Private cPB As Long, cEB As Long, cUfo As Long, cExpl As Long

'--- Etat du jeu ----------------------------------------------------------------
Private WS As Worksheet
Private Alive(0 To AR - 1, 0 To AC - 1) As Boolean
Private AliveCount As Long, OffX As Long, OffY As Long, DirX As Long, Anim As Long
Private Shield(0 To FH - 1, 0 To FW - 1) As Boolean
Private PX As Long
Private PBActive As Boolean, PBx As Long, PBy As Long
Private EBActive(0 To NEB - 1) As Boolean, EBx(0 To NEB - 1) As Long, EBy(0 To NEB - 1) As Long
Private UfoActive As Boolean, UfoX As Long, UfoDir As Long
Private ExplX As Long, ExplY As Long, ExplUntil As Long
Private PlayerFlash As Boolean
Private Score As Long, Lives As Long, Wave As Long, HighScore As Long
Private Disp(0 To FH - 1, 0 To FW - 1) As Long
Private PrevKey(0 To 255) As Boolean

'===============================================================================
'  POINT D'ENTREE
'===============================================================================
Public Sub SpaceInvaders()
    Dim quitGame As Boolean

    On Error GoTo Fin

    InitColors
    SetupSheet
    Randomize
    HighScore = LoadRecord("InvadersRecord")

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
        On Error GoTo 0
    End If
    If errNum <> 0 Then
        MsgBox "Erreur " & errNum & " : " & errDesc, vbExclamation, "Space Invaders"
    End If
End Sub

'===============================================================================
'  BOUCLE DE JEU  (True = le joueur a quitté, False = game over)
'===============================================================================
Private Function PlayGame() As Boolean
    Dim nowT As Long, tStep As Long, tPB As Long, tEB As Long, tMove As Long
    Dim tFire As Long, tUfo As Long, nextUfo As Long
    Dim paused As Boolean, heldMove As Boolean, dx As Long

    Score = 0: Lives = 3: Wave = 1
    InitWave
    ResetDisp
    ResetKeys
    ShowMsg ""
    UpdateHud

    nowT = GetTickCount()
    tStep = nowT: tPB = nowT: tEB = nowT: tFire = nowT: tUfo = nowT
    nextUfo = nowT + 15000 + CLng(Rnd() * 10000)

    Do
        DoEvents
        nowT = GetTickCount()

        If Pressed(VK_ESCAPE) Then
            PlayGame = True
            Exit Function
        End If

        If Pressed(VK_P) Then
            paused = Not paused
            ShowMsg IIf(paused, "PAUSE  (P pour reprendre)", "")
            tStep = nowT: tPB = nowT: tEB = nowT: tFire = nowT: tUfo = nowT
            nextUfo = nowT + 15000
        End If

        If Not paused Then
            '--- Déplacement du vaisseau ------------------------------------
            dx = 0
            If KeyDown(VK_LEFT) Then dx = dx - 1
            If KeyDown(VK_RIGHT) Then dx = dx + 1
            If dx <> 0 Then
                If Not heldMove Or nowT - tMove >= 45 Then
                    PX = PX + dx
                    If PX < 1 Then PX = 1
                    If PX > FW - 2 Then PX = FW - 2
                    tMove = nowT
                    heldMove = True
                End If
            Else
                heldMove = False
            End If

            '--- Tir du joueur (un seul missile à la fois) ------------------
            If KeyDown(VK_SPACE) Or KeyDown(VK_UP) Then
                If Not PBActive Then
                    PBActive = True
                    PBx = PX
                    PBy = PLAYER_ROW - 2
                    tPB = nowT
                    CheckPlayerBullet
                End If
            End If

            If PBActive And nowT - tPB >= 18 Then
                tPB = nowT
                PBy = PBy - 1
                If PBy < 0 Then
                    PBActive = False
                Else
                    CheckPlayerBullet
                End If
            End If

            '--- Déplacement de la formation --------------------------------
            If nowT - tStep >= StepMs() Then
                tStep = nowT
                If StepFormation() Then GoTo GameOver   ' les aliens ont atterri
                CheckPlayerBullet
            End If

            '--- Tirs des aliens --------------------------------------------
            If nowT - tFire >= FireMs() Then
                tFire = nowT
                AlienFire
            End If

            If nowT - tEB >= 55 Then
                tEB = nowT
                If MoveAlienBullets() Then
                    If Not PlayerHit() Then GoTo GameOver
                    nowT = GetTickCount()
                    tStep = nowT: tPB = nowT: tEB = nowT: tFire = nowT
                End If
                CheckPlayerBullet
            End If

            '--- Soucoupe bonus ---------------------------------------------
            If UfoActive Then
                If nowT - tUfo >= 90 Then
                    tUfo = nowT
                    UfoX = UfoX + UfoDir
                    If UfoX < -3 Or UfoX > FW Then UfoActive = False
                    CheckPlayerBullet
                End If
            ElseIf nowT >= nextUfo Then
                UfoActive = True
                UfoDir = IIf(Rnd() < 0.5, 1, -1)
                UfoX = IIf(UfoDir = 1, -3, FW)
                tUfo = nowT
                nextUfo = nowT + 20000 + CLng(Rnd() * 15000)
            End If

            '--- Vague terminée ---------------------------------------------
            If AliveCount = 0 Then
                Render
                ShowMsg "VAGUE " & Wave & " TERMINEE !"
                PauseMs 1200
                ShowMsg ""
                Wave = Wave + 1
                InitWave
                UpdateHud
                nowT = GetTickCount()
                tStep = nowT: tPB = nowT: tEB = nowT: tFire = nowT
            End If

            Render
        End If

        Sleep 4
    Loop

GameOver:
    Render
    If Score > HighScore Then
        HighScore = Score
        SaveRecord "InvadersRecord", HighScore
    End If
    UpdateHud
    ShowMsg "GAME OVER  -  Entrée : rejouer   Echap : quitter"
    PlayGame = False
End Function

Private Function WaitAfterGameOver() As Boolean
    ResetKeys
    Do
        DoEvents
        If Pressed(VK_ESCAPE) Then WaitAfterGameOver = True: Exit Function
        If Pressed(VK_RETURN) Then WaitAfterGameOver = False: Exit Function
        Sleep 20
    Loop
End Function

'===============================================================================
'  LOGIQUE
'===============================================================================
Private Sub InitWave()
    Dim r As Long, c As Long, i As Long, x0 As Long
    Dim bx As Variant

    For r = 0 To AR - 1
        For c = 0 To AC - 1
            Alive(r, c) = True
        Next c
    Next r
    AliveCount = AR * AC
    OffX = 1
    OffY = 2 + IIf(Wave - 1 > 4, 4, Wave - 1)
    DirX = 1
    Anim = 0

    ' Quatre boucliers en forme d'arche
    Erase Shield
    bx = Array(4, 11, 18, 25)
    For i = 0 To 3
        x0 = bx(i)
        Shield(SHIELD_ROW - 1, x0 + 1) = True
        Shield(SHIELD_ROW - 1, x0 + 2) = True
        For c = 0 To 3
            Shield(SHIELD_ROW, x0 + c) = True
        Next c
        Shield(SHIELD_ROW + 1, x0) = True
        Shield(SHIELD_ROW + 1, x0 + 3) = True
    Next i

    PX = FW \ 2
    PBActive = False
    For i = 0 To NEB - 1: EBActive(i) = False: Next i
    UfoActive = False
    ExplUntil = 0
    PlayerFlash = False
End Sub

' Plus il reste peu d'aliens, plus ils vont vite.
Private Function StepMs() As Long
    Dim f As Double
    f = 1 - IIf(Wave - 1 > 6, 6, Wave - 1) * 0.08
    StepMs = CLng((30 + 12 * AliveCount) * f)
End Function

Private Function FireMs() As Long
    FireMs = 1000 - (Wave - 1) * 100
    If FireMs < 250 Then FireMs = 250
End Function

' Déplace la formation. Renvoie True si les aliens ont atteint le sol.
Private Function StepFormation() As Boolean
    Dim r As Long, c As Long, minC As Long, maxC As Long, maxR As Long
    Dim leftX As Long, rightX As Long, y As Long, x As Long

    minC = AC: maxC = -1: maxR = -1
    For r = 0 To AR - 1
        For c = 0 To AC - 1
            If Alive(r, c) Then
                If c < minC Then minC = c
                If c > maxC Then maxC = c
                If r > maxR Then maxR = r
            End If
        Next c
    Next r
    If maxC < 0 Then Exit Function

    leftX = OffX + 3 * minC
    rightX = OffX + 3 * maxC + 1
    If (DirX = 1 And rightX + 1 > FW - 1) Or (DirX = -1 And leftX - 1 < 0) Then
        OffY = OffY + 1
        DirX = -DirX
    Else
        OffX = OffX + DirX
    End If
    Anim = 1 - Anim

    ' Les aliens détruisent les boucliers qu'ils traversent
    For r = 0 To AR - 1
        For c = 0 To AC - 1
            If Alive(r, c) Then
                y = OffY + 2 * r
                x = OffX + 3 * c
                If y < FH Then
                    Shield(y, x) = False
                    Shield(y, x + 1) = False
                End If
            End If
        Next c
    Next r

    StepFormation = (OffY + 2 * maxR >= PLAYER_ROW - 1)
End Function

' Un alien du bas d'une colonne tire (souvent au-dessus du joueur).
Private Sub AlienFire()
    Dim i As Long, slot As Long, c As Long, r As Long, best As Long
    Dim cols(0 To AC - 1) As Long, n As Long, d As Long, bestD As Long

    slot = -1
    For i = 0 To NEB - 1
        If Not EBActive(i) Then slot = i: Exit For
    Next i
    If slot < 0 Then Exit Sub

    For c = 0 To AC - 1
        For r = 0 To AR - 1
            If Alive(r, c) Then cols(n) = c: n = n + 1: Exit For
        Next r
    Next c
    If n = 0 Then Exit Sub

    If Rnd() < 0.4 Then
        bestD = 999
        For i = 0 To n - 1
            d = Abs(OffX + 3 * cols(i) - PX)
            If d < bestD Then bestD = d: best = cols(i)
        Next i
        c = best
    Else
        c = cols(Int(Rnd() * n))
    End If

    For r = AR - 1 To 0 Step -1
        If Alive(r, c) Then Exit For
    Next r

    EBx(slot) = OffX + 3 * c + Int(Rnd() * 2)
    EBy(slot) = OffY + 2 * r + 1
    If EBy(slot) < FH Then EBActive(slot) = True
End Sub

' Fait descendre les tirs aliens. Renvoie True si le joueur est touché.
Private Function MoveAlienBullets() As Boolean
    Dim i As Long
    For i = 0 To NEB - 1
        If EBActive(i) Then
            EBy(i) = EBy(i) + 1
            If EBy(i) >= FH Then
                EBActive(i) = False
            ElseIf Shield(EBy(i), EBx(i)) Then
                Shield(EBy(i), EBx(i)) = False
                EBActive(i) = False
            ElseIf HitsPlayer(EBx(i), EBy(i)) Then
                EBActive(i) = False
                MoveAlienBullets = True
            End If
        End If
    Next i
End Function

Private Function HitsPlayer(ByVal x As Long, ByVal y As Long) As Boolean
    HitsPlayer = (y = PLAYER_ROW - 1 And x = PX) Or (y = PLAYER_ROW And Abs(x - PX) <= 1)
End Function

' Le joueur est touché. Renvoie False si c'est la fin de la partie.
Private Function PlayerHit() As Boolean
    Dim i As Long, k As Long
    Lives = Lives - 1
    UpdateHud
    PBActive = False
    For i = 0 To NEB - 1: EBActive(i) = False: Next i
    For k = 1 To 6
        PlayerFlash = (k Mod 2 = 1)
        Render
        PauseMs 150
    Next k
    PlayerFlash = False
    If Lives <= 0 Then Exit Function
    PX = FW \ 2
    PlayerHit = True
End Function

' Collisions du missile du joueur
Private Sub CheckPlayerBullet()
    Dim x As Long, y As Long, rel As Long, relx As Long, r As Long, c As Long, i As Long
    Dim pts As Variant

    If Not PBActive Then Exit Sub
    x = PBx: y = PBy

    ' Soucoupe
    If UfoActive And y = 0 And x >= UfoX And x <= UfoX + 2 Then
        pts = Array(50, 100, 150, 300)
        Score = Score + pts(Int(Rnd() * 4))
        UfoActive = False
        Explode UfoX + 1, 0
        PBActive = False
        UpdateHud
        Exit Sub
    End If

    ' Aliens (chaque alien fait 2 cases de large, espacés de 3 colonnes et 2 lignes)
    rel = y - OffY
    relx = x - OffX
    If rel >= 0 And relx >= 0 Then
        If rel Mod 2 = 0 And relx Mod 3 < 2 Then
            r = rel \ 2
            c = relx \ 3
            If r < AR And c < AC Then
                If Alive(r, c) Then
                    Alive(r, c) = False
                    AliveCount = AliveCount - 1
                    If r = 0 Then
                        Score = Score + 30
                    ElseIf r <= 2 Then
                        Score = Score + 20
                    Else
                        Score = Score + 10
                    End If
                    Explode OffX + 3 * c, OffY + 2 * r
                    PBActive = False
                    UpdateHud
                    Exit Sub
                End If
            End If
        End If
    End If

    ' Boucliers
    If Shield(y, x) Then
        Shield(y, x) = False
        PBActive = False
        Exit Sub
    End If

    ' Tirs aliens
    For i = 0 To NEB - 1
        If EBActive(i) Then
            If EBx(i) = x And EBy(i) = y Then
                EBActive(i) = False
                PBActive = False
                Exit Sub
            End If
        End If
    Next i
End Sub

Private Sub Explode(ByVal x As Long, ByVal y As Long)
    ExplX = x: ExplY = y
    ExplUntil = GetTickCount() + 150
End Sub

'===============================================================================
'  AFFICHAGE
'===============================================================================
Private Sub Render()
    Dim t(0 To FH - 1, 0 To FW - 1) As Long
    Dim r As Long, c As Long, x As Long, y As Long, i As Long, k As Long
    Dim col As Long, changes As Long, kind As Long

    For y = 0 To FH - 1
        For x = 0 To FW - 1
            If Shield(y, x) Then t(y, x) = cShield Else t(y, x) = cField
        Next x
    Next y

    ' Aliens
    For r = 0 To AR - 1
        If r = 0 Then
            kind = 0
        ElseIf r <= 2 Then
            kind = 1
        Else
            kind = 2
        End If
        For c = 0 To AC - 1
            If Alive(r, c) Then
                y = OffY + 2 * r
                x = OffX + 3 * c
                If y < FH Then
                    t(y, x) = cAlien(kind, Anim)
                    t(y, x + 1) = cAlien(kind, 1 - Anim)
                End If
            End If
        Next c
    Next r

    ' Explosion
    If ExplUntil <> 0 Then
        If GetTickCount() < ExplUntil Then
            For k = 0 To 1
                If ExplX + k >= 0 And ExplX + k < FW Then t(ExplY, ExplX + k) = cExpl
            Next k
        Else
            ExplUntil = 0
        End If
    End If

    ' Soucoupe
    If UfoActive Then
        For k = 0 To 2
            x = UfoX + k
            If x >= 0 And x < FW Then t(0, x) = cUfo
        Next k
    End If

    ' Vaisseau
    col = IIf(PlayerFlash, cPlayerHit, cPlayer)
    t(PLAYER_ROW - 1, PX) = col
    For k = -1 To 1
        t(PLAYER_ROW, PX + k) = col
    Next k

    ' Missiles
    If PBActive Then t(PBy, PBx) = cPB
    For i = 0 To NEB - 1
        If EBActive(i) Then t(EBy(i), EBx(i)) = cEB
    Next i

    For y = 0 To FH - 1
        For x = 0 To FW - 1
            If t(y, x) <> Disp(y, x) Then changes = changes + 1
        Next x
    Next y
    If changes = 0 Then Exit Sub

    If changes > 30 Then Application.ScreenUpdating = False
    For y = 0 To FH - 1
        For x = 0 To FW - 1
            If t(y, x) <> Disp(y, x) Then
                WS.Cells(TOP_ROW + y, LEFT_COL + x).Interior.Color = t(y, x)
                Disp(y, x) = t(y, x)
            End If
        Next x
    Next y
    If changes > 30 Then Application.ScreenUpdating = True
End Sub

Private Sub ResetDisp()
    Dim x As Long, y As Long
    For y = 0 To FH - 1
        For x = 0 To FW - 1
            Disp(y, x) = -1
        Next x
    Next y
End Sub

Private Sub UpdateHud()
    Dim k As Long
    WS.Cells(5, PANEL_COL).Value = CStr(Score)
    WS.Cells(8, PANEL_COL).Value = CStr(IIf(Score > HighScore, Score, HighScore))
    WS.Cells(14, PANEL_COL).Value = CStr(Wave)
    ' Vies : petits vaisseaux
    For k = 0 To 4
        WS.Cells(11, PANEL_COL + 2 * k).Interior.Color = IIf(k < Lives, cPlayer, cBg)
    Next k
End Sub

Private Sub ShowMsg(ByVal txt As String)
    WS.Cells(1, PANEL_COL).Value = txt
End Sub

Private Sub PauseMs(ByVal ms As Long)
    Dim t0 As Long
    t0 = GetTickCount()
    Do While GetTickCount() - t0 < ms
        DoEvents
        Sleep 10
    Loop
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
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets("Invaders").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set WS = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    WS.Name = "Invaders"
    WS.Activate

    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .Zoom = 100
        .ScrollRow = 1
        .ScrollColumn = 1
    End With

    With WS.Range("A1:BH40")
        .Interior.Color = cBg
        .Font.Name = "Consolas"
        .Font.Size = 9
        .Font.Color = RGB(220, 220, 235)
        .NumberFormat = "@"
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    WS.Columns("A:BH").ColumnWidth = 1.29     ' ~14 pixels
    WS.Rows("1:40").RowHeight = 10.5          ' ~14 pixels
    WS.Rows(1).RowHeight = 18

    ' Cadre
    For r = TOP_ROW - 1 To TOP_ROW + FH
        WS.Cells(r, LEFT_COL - 1).Interior.Color = cFrame
        WS.Cells(r, LEFT_COL + FW).Interior.Color = cFrame
    Next r
    For c = LEFT_COL - 1 To LEFT_COL + FW
        WS.Cells(TOP_ROW - 1, c).Interior.Color = cFrame
        WS.Cells(TOP_ROW + FH, c).Interior.Color = cFrame
    Next c
    WS.Range(WS.Cells(TOP_ROW, LEFT_COL), WS.Cells(TOP_ROW + FH - 1, LEFT_COL + FW - 1)).Interior.Color = cField

    With WS.Cells(1, LEFT_COL)
        .Value = "S P A C E   I N V A D E R S"
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(80, 255, 120)
    End With
    With WS.Cells(1, PANEL_COL)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Color = RGB(255, 220, 0)
    End With

    PanelLabel 4, "SCORE"
    PanelLabel 7, "RECORD"
    PanelLabel 10, "VIES"
    PanelLabel 13, "VAGUE"
    For r = 5 To 14 Step 3
        WS.Cells(r, PANEL_COL).Font.Bold = True
        WS.Cells(r, PANEL_COL).Font.Size = 10
        WS.Cells(r, PANEL_COL).Font.Color = RGB(255, 255, 255)
    Next r

    HelpLine 17, "Gauche/Droite : déplacer"
    HelpLine 18, "Espace / Haut : tirer"
    HelpLine 19, "P : pause   Echap : quitter"
    HelpLine 21, "Points : 10 / 20 / 30"
    HelpLine 22, "Soucoupe : 50 à 300"

    WS.Cells(1, 1).Select
    WS.ScrollArea = "A1"
    Application.ScreenUpdating = True
End Sub

Private Sub PanelLabel(ByVal r As Long, ByVal txt As String)
    With WS.Cells(r, PANEL_COL)
        .Value = txt
        .Font.Bold = True
        .Font.Color = RGB(140, 140, 170)
    End With
End Sub

Private Sub HelpLine(ByVal r As Long, ByVal txt As String)
    With WS.Cells(r, PANEL_COL)
        .Value = txt
        .Font.Size = 8
        .Font.Color = RGB(120, 120, 150)
    End With
End Sub

Private Sub InitColors()
    cBg = RGB(8, 8, 18)
    cFrame = RGB(70, 70, 100)
    cField = RGB(0, 0, 0)
    cAlien(0, 0) = RGB(240, 70, 220): cAlien(0, 1) = RGB(180, 40, 160)   ' haut : magenta
    cAlien(1, 0) = RGB(60, 220, 240): cAlien(1, 1) = RGB(30, 150, 180)   ' milieu : cyan
    cAlien(2, 0) = RGB(250, 230, 70): cAlien(2, 1) = RGB(190, 170, 30)   ' bas : jaune
    cPlayer = RGB(60, 235, 90)
    cPlayerHit = RGB(255, 50, 50)
    cShield = RGB(40, 160, 70)
    cPB = RGB(255, 255, 255)
    cEB = RGB(255, 140, 30)
    cUfo = RGB(235, 30, 40)
    cExpl = RGB(255, 255, 200)
End Sub

'===============================================================================
'  CLAVIER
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
