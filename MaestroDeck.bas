'=====================================================================
'  MAESTRO MOBILE AUTOMATION - animated 8-slide deck builder
'  Light brand theme: white background, brand red, dark text.
'
'  HOW TO RUN (Mac PowerPoint)
'    1. Open PowerPoint with any presentation (a blank one is fine)
'    2. Tools > Macro > Visual Basic Editor
'    3. Insert > Module, then paste ALL of this code
'    4. Click anywhere inside "BuildMaestroDeck" and press Run (play button)
'  HOW TO RUN (Windows PowerPoint): Alt+F11 > Insert > Module > paste > F5
'
'  A NEW presentation is created. Save it as .pptx and start the
'  slide show to see the animations. Talking points are in the
'  speaker notes of every slide.
'
'  SLIDES
'    1 Title                       5 No New Tools (runs on LambdaTest)
'    2 Same Login Test, Two Ways   6 Plugs Into Our CI Pipeline
'    3 Why It's Faster             7 Progress & Next Steps
'    4 Live Demo                   8 Summary + Ask + Questions
'=====================================================================
Option Explicit

'------------------- SETTINGS: edit these ----------------------------
' Full path to your login demo video. Leave "" to get a placeholder.
'   Mac:     "/Users/yourname/Desktop/login-demo.mp4"
'   Windows: "C:\Users\yourname\Desktop\login-demo.mp4"
Private Const DEMO_VIDEO_PATH As String = ""

' Full path to the official company logo (PNG with a transparent
' background works best). Leave "" for no logo.
Private Const LOGO_PATH As String = ""

' Brand colour as hex (Staples red). Change it if your brand guide differs.
Private Const BRAND_HEX As String = "CC0000"

' Your CI tool name for slide 6, e.g. "Jenkins", "GitHub Actions", "GitLab"
Private Const CI_TOOL As String = "CI"

' Average Maestro run time: our 4 passed HyperExecute runs (40/45/51/52 s)
Private Const RUN_TIME As String = "47 sec"

' App id shown in the Maestro sample on slide 2
Private Const APP_ID As String = "com.rogerandmaryapp"

' True  = every slide animates by itself (just press Next between slides)
' False = the key moments wait for your click
Private Const AUTO_PLAY As Boolean = True

Private Const FONT_MAIN As String = "Arial"
Private Const FONT_CODE As String = "Courier New"
'---------------------------------------------------------------------

Private C_BG As Long, C_CARD As Long, C_LINE As Long, C_INK As Long, C_TEXT2 As Long
Private C_GREY As Long, C_RED As Long, C_RED_TINT As Long, C_GREEN As Long, C_GREEN_TINT As Long
Private C_WHITE As Long, C_PHONE As Long
Private gCount As Long
Private gNote As String
Private gFollow As Collection   ' shapes that could not be grouped: leader name -> follower names
Private gGroupMode As Long      ' 0 = not tried yet, 1 = Range.Group works, 2 = select+group works, 3 = no grouping
Private gAnimFail As Long       ' animations PowerPoint refused to add
Private gLogoFailed As Boolean

'=====================================================================
'  MAIN
'=====================================================================
Public Sub BuildMaestroDeck()
    Dim pres As Presentation
    Dim stage As String
    On Error GoTo Failed

    InitColors
    gCount = 0
    gNote = ""
    gGroupMode = 0
    gAnimFail = 0
    gLogoFailed = False
    Set gFollow = New Collection

    stage = "the new presentation"
    Set pres = Presentations.Add(msoTrue)
    pres.PageSetup.SlideWidth = 960
    pres.PageSetup.SlideHeight = 540
    ' PowerPoint for Mac only groups shapes in the window it is showing
    On Error Resume Next
    pres.Windows(1).Activate
    On Error GoTo Failed

    stage = "slide 1 (Title)": Slide1_Title pres
    stage = "slide 2 (Code)": Slide2_Code pres
    stage = "slide 3 (Why It's Faster)": Slide3_Faster pres
    stage = "slide 4 (Live Demo)": Slide4_Demo pres
    stage = "slide 5 (No New Tools)": Slide5_Tools pres
    stage = "slide 6 (CI Pipeline)": Slide6_CI pres
    stage = "slide 7 (Progress)": Slide7_Progress pres
    stage = "slide 8 (Summary)": Slide8_Summary pres

    On Error Resume Next
    pres.Windows(1).Selection.Unselect
    pres.Windows(1).View.GotoSlide 1
    On Error GoTo Failed
    If Len(LOGO_PATH) = 0 Then
        gNote = gNote & vbCr & vbCr & "No logo yet: put the logo file path in LOGO_PATH at the top " & _
                "of the code and run again, or insert the logo yourself."
    End If
    If gAnimFail > 0 Then
        gNote = gNote & vbCr & vbCr & gAnimFail & " animation(s) were not supported by this " & _
                "PowerPoint version and were skipped."
    End If

    MsgBox "Your Maestro deck is ready (8 slides)." & vbCr & _
           "Save it as .pptx, then start the slide show to see the animations." & _
           gNote, vbInformation, "Maestro deck"
    Exit Sub

Failed:
    MsgBox "Stopped while building " & stage & ":" & vbCr & Err.Description, _
           vbExclamation, "Maestro deck"
End Sub

Private Sub InitColors()
    C_RED = HexColor(BRAND_HEX, RGB(204, 0, 0))
    C_RED_TINT = Tint(C_RED, 0.9)
    C_BG = RGB(255, 255, 255)
    C_CARD = RGB(246, 247, 249)
    C_LINE = RGB(222, 225, 231)
    C_INK = RGB(28, 28, 32)
    C_TEXT2 = RGB(96, 102, 114)
    C_GREY = RGB(158, 164, 176)
    C_GREEN = RGB(22, 163, 74)
    C_GREEN_TINT = Tint(C_GREEN, 0.88)
    C_WHITE = RGB(255, 255, 255)
    C_PHONE = RGB(34, 34, 40)
End Sub

'=====================================================================
'  SLIDE 1 - TITLE
'=====================================================================
Private Sub Slide1_Title(pres As Presentation)
    Dim sld As Slide
    Dim tagT As Shape, ttl As Shape, sub1 As Shape, bar As Shape, disc As Shape
    Dim ph As Shape, hdr As Shape, ring As Shape, ck As Shape
    Dim f1 As Shape, f2 As Shape, btn As Shape
    Set sld = NewSlide(pres, False)
    AddLogo sld, 70, 64, 220, 60, False

    ' Left: title block
    Set tagT = Txt(sld, "MOBILE TEST AUTOMATION", 70, 165, 440, 24, 14, C_RED, True, ppAlignLeft)
    Set ttl = Txt(sld, "Maestro", 64, 190, 520, 90, 72, C_INK, True, ppAlignLeft)
    Set sub1 = Txt(sld, "Build faster. Run faster.", 70, 282, 480, 40, 26, C_TEXT2, False, ppAlignLeft)
    Set bar = Shp(sld, msoShapeRoundedRectangle, 70, 342, 110, 6, C_RED)
    bar.Adjustments(1) = 0.5

    ' Right: brand disc + phone with a mini login screen
    Set disc = Shp(sld, msoShapeOval, 490, 40, 460, 460, C_RED_TINT)
    Set ph = Phone(sld, 620, 70, 200, 400, C_WHITE)
    Set hdr = Shp(sld, msoShapeRoundedRectangle, 650, 135, 60, 10, C_RED)
    hdr.Adjustments(1) = 0.5
    Set ring = Shp(sld, msoShapeOval, 680, 175, 80, 80, -1, C_GREEN, 2)
    Set ck = CheckBadge(sld, 720, 215, 62)
    Set f1 = Shp(sld, msoShapeRoundedRectangle, 648, 277, 144, 26, RGB(246, 246, 248), C_LINE, 1)
    SetText f1, "Email", 9, C_GREY, False, ppAlignLeft
    Set f2 = Shp(sld, msoShapeRoundedRectangle, 648, 313, 144, 26, RGB(246, 246, 248), C_LINE, 1)
    SetText f2, "Password", 9, C_GREY, False, ppAlignLeft
    Set btn = Shp(sld, msoShapeRoundedRectangle, 648, 355, 144, 30, C_RED)
    btn.Adjustments(1) = 0.5
    SetText btn, "Sign in", 10, C_WHITE, True

    ' Animations
    Anim sld, ttl, msoAnimEffectFly, 3, 0, 0.8, msoAnimDirectionLeft
    Anim sld, tagT, msoAnimEffectFade, 2, 0.3, 0.6
    Anim sld, sub1, msoAnimEffectFade, 2, 0.6, 0.8
    Anim sld, bar, msoAnimEffectWipe, 2, 0.9, 0.6, msoAnimDirectionLeft
    Anim sld, disc, msoAnimEffectZoom, 2, 0, 0.8
    Anim sld, ph, msoAnimEffectRiseUp, 2, 0.2, 1
    Anim sld, hdr, msoAnimEffectFade, 3, 0, 0.3
    Anim sld, f1, msoAnimEffectWipe, 3, 0, 0.3, msoAnimDirectionLeft
    Anim sld, f2, msoAnimEffectWipe, 3, 0, 0.3, msoAnimDirectionLeft
    Anim sld, btn, msoAnimEffectZoom, 3, 0, 0.3
    Anim sld, ck, msoAnimEffectZoom, 3, 0.1, 0.45
    Anim sld, ring, msoAnimEffectZoom, 2, 0.3, 0.5
    Pulse sld, ck, 3, 0, 118, 2

    SetNotes sld, "Goal: show how Maestro can make our mobile test automation faster." & vbCr & _
        "Faster to write tests, faster to run them, and it runs on the tools we already use." & vbCr & _
        "Includes a short live demo of our login flow."
End Sub

'=====================================================================
'  SLIDE 2 - SAME LOGIN TEST, TWO WAYS (sample code)
'=====================================================================
Private Sub Slide2_Code(pres As Presentation)
    Dim sld As Slide, ttl As Shape
    Dim lc As Shape, ld As Shape, ll As Shape, lCard As Shape, jv As Shape
    Dim rc As Shape, rd As Shape, rl As Shape, rCard As Shape
    Dim vs As Shape, ck As Shape
    Dim yl(0 To 9) As Shape, yaml As Variant, i As Long
    Set sld = NewSlide(pres)
    Set ttl = SlideTitle(sld, "Same Login Test. Two Ways.")

    ' Left card: Selenium / Appium (Java)
    Set lc = Shp(sld, msoShapeRoundedRectangle, 44, 100, 424, 408, C_CARD, C_LINE, 1)
    lc.Adjustments(1) = 0.04
    Set ld = Shp(sld, msoShapeOval, 64, 118, 10, 10, C_GREY)
    Set ll = Txt(sld, "SELENIUM / APPIUM  " & ChrW(183) & "  Java", 82, 111, 360, 24, 12, C_GREY, True, ppAlignLeft)
    Set lCard = Grp(sld, lc, ld, ll)
    Set jv = Txt(sld, JavaSample(), 64, 140, 396, 362, 7, RGB(110, 116, 130), False, ppAlignLeft, FONT_CODE)
    jv.TextFrame.VerticalAnchor = msoAnchorTop
    jv.TextFrame.WordWrap = msoFalse

    ' Right card: Maestro (YAML)
    Set rc = Shp(sld, msoShapeRoundedRectangle, 492, 100, 424, 408, C_WHITE, C_RED, 2)
    rc.Adjustments(1) = 0.04
    AddShadow rc
    Set rd = Shp(sld, msoShapeOval, 512, 118, 10, 10, C_RED)
    Set rl = Txt(sld, "MAESTRO  " & ChrW(183) & "  YAML", 530, 111, 360, 24, 12, C_RED, True, ppAlignLeft)
    Set rCard = Grp(sld, rc, rd, rl)

    yaml = Array("appId: " & APP_ID, "---", "- launchApp:", "    clearState: true", _
                 "- tapOn: `Email address`", "- inputText: ${EMAIL}", _
                 "- tapOn: `I know my password`", "- tapOn: `Password`", _
                 "- inputText: ${PASSWORD}", "- tapOn: `Sign in`")
    For i = 0 To UBound(yaml)
        Set yl(i) = CodeLine(sld, Q(CStr(yaml(i))), 516, 160 + i * 30, 380, 26, 15, C_RED, C_INK)
    Next i

    ' VS badge between the cards + check on the Maestro card
    Set vs = Shp(sld, msoShapeOval, 452, 276, 56, 56, C_WHITE, C_LINE, 2)
    SetText vs, "VS", 16, C_INK, True
    AddShadow vs
    Set ck = CheckBadge(sld, 898, 110, 46)

    ' Animations
    Anim sld, ttl, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, lCard, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, jv, msoAnimEffectWipe, 3, 0, 2.6, msoAnimDirectionUp
    Anim sld, vs, msoAnimEffectGrowAndTurn, 1, 0, 0.6
    Anim sld, rCard, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionRight
    For i = 0 To UBound(yaml)
        If i = 0 Then
            Anim sld, yl(i), msoAnimEffectWipe, 3, 0, 0.25, msoAnimDirectionLeft
        Else
            Anim sld, yl(i), msoAnimEffectWipe, 2, i * 0.12, 0.25, msoAnimDirectionLeft
        End If
    Next i
    Anim sld, ck, msoAnimEffectZoom, 3, 0, 0.4
    Pulse sld, ck, 3, 0, 120, 2

    SetNotes sld, "The same login test, written two ways." & vbCr & _
        "Left: typical Selenium/Appium Java - driver setup, explicit waits, locators, teardown." & vbCr & _
        "Right: Maestro YAML - only the steps a user takes. Anyone (QA, dev, product) can read it." & vbCr & _
        "Less code means less to write, review and maintain."
End Sub

'=====================================================================
'  SLIDE 3 - WHY IT'S FASTER (build + run, stopwatch in the middle)
'=====================================================================
Private Sub Slide3_Faster(pres As Presentation)
    Const PI As Double = 3.14159265358979
    Dim sld As Slide, ttl As Shape, hL As Shape, hR As Shape
    Dim l1 As Shape, l2 As Shape, l3 As Shape, r1c As Shape, r2c As Shape, r3c As Shape
    Dim stem As Shape, btnTop As Shape, btnSide As Shape, ring As Shape, tick As Shape
    Dim body As Shape, hand As Shape, hub As Shape, gring As Shape, ck As Shape
    Dim arr() As Variant, i As Long, a As Double, r1 As Single
    Dim cx As Single, cy As Single
    Set sld = NewSlide(pres)
    Set ttl = SlideTitle(sld, "Why It's Faster")
    cx = 480: cy = 300

    ' Column headers
    Set hL = Txt(sld, "FASTER TO BUILD", 48, 130, 300, 26, 15, C_RED, True, ppAlignLeft)
    Set hR = Txt(sld, "FASTER TO RUN", 612, 130, 300, 26, 15, C_RED, True, ppAlignRight)

    ' Reasons
    Set l1 = Chip(sld, 48, 172, 300, 72, "doc", "Plain YAML", C_RED)
    Set l2 = Chip(sld, 48, 262, 300, 72, "bolt", "No Compile Step", C_RED)
    Set l3 = Chip(sld, 48, 352, 300, 72, "eye", "Live Preview", C_RED)
    Set r1c = Chip(sld, 612, 172, 300, 72, "hourglass", "Auto-Waits", C_RED)
    Set r2c = Chip(sld, 612, 262, 300, 72, "server", "No Appium Server", C_RED)
    Set r3c = Chip(sld, 612, 352, 300, 72, "retry", "Fewer Flaky Reruns", C_RED)

    ' Stopwatch body
    Set stem = Shp(sld, msoShapeRectangle, cx - 8, cy - 118, 16, 26, C_GREY)
    Set btnTop = Shp(sld, msoShapeRoundedRectangle, cx - 20, cy - 128, 40, 16, C_GREY)
    Set btnSide = Shp(sld, msoShapeRoundedRectangle, cx + 58, cy - 77, 26, 12, C_GREY)
    btnSide.Rotation = 45
    Set ring = Shp(sld, msoShapeOval, cx - 90, cy - 90, 180, 180, C_WHITE, C_GREY, 8)
    AddShadow ring
    ReDim arr(0 To 15)
    arr(0) = stem.Name: arr(1) = btnTop.Name: arr(2) = btnSide.Name: arr(3) = ring.Name
    For i = 0 To 11
        a = i * PI / 6
        If i Mod 3 = 0 Then r1 = 60 Else r1 = 67
        Set tick = Ln(sld, cx + r1 * Sin(a), cy - r1 * Cos(a), cx + 76 * Sin(a), cy - 76 * Cos(a), C_GREY, 3)
        arr(4 + i) = tick.Name
    Next i
    Set body = GrpNames(sld, arr)

    ' Hand: a thin pie wedge. Its box is centred on the stopwatch, so it
    ' spins around the centre without needing a group.
    Set hand = Shp(sld, msoShapePie, cx - 70, cy - 70, 140, 140, C_INK)
    hand.Adjustments(1) = 267
    hand.Adjustments(2) = 273
    Set hub = Shp(sld, msoShapeOval, cx - 7, cy - 7, 14, 14, C_RED)

    ' Green "done" ring + check
    Set gring = Shp(sld, msoShapeOval, cx - 90, cy - 90, 180, 180, -1, C_GREEN, 8)
    AddGlow gring, C_GREEN, 10
    Set ck = CheckBadge(sld, cx + 70, cy + 70, 50)

    ' Animations
    Anim sld, ttl, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, body, msoAnimEffectZoom, 3, 0, 0.6
    Anim sld, hand, msoAnimEffectFade, 2, 0.4, 0.3
    Anim sld, hub, msoAnimEffectFade, 2, 0.4, 0.3
    ' Build reasons
    Anim sld, hL, msoAnimEffectWipe, 1, 0, 0.4, msoAnimDirectionLeft
    Anim sld, l1, msoAnimEffectRiseUp, 2, 0.2, 0.5
    Anim sld, l2, msoAnimEffectRiseUp, 2, 0.45, 0.5
    Anim sld, l3, msoAnimEffectRiseUp, 2, 0.7, 0.5
    ' Run reasons while the stopwatch spins
    Anim sld, hR, msoAnimEffectWipe, 1, 0, 0.4, msoAnimDirectionRight
    Spin sld, hand, 2, 1.8, 1080
    Anim sld, r1c, msoAnimEffectRiseUp, 2, 0.2, 0.5
    Anim sld, r2c, msoAnimEffectRiseUp, 2, 0.45, 0.5
    Anim sld, r3c, msoAnimEffectRiseUp, 2, 0.7, 0.5
    Anim sld, gring, msoAnimEffectFade, 3, 0, 0.4
    Anim sld, ck, msoAnimEffectZoom, 2, 0.1, 0.4
    Pulse sld, ck, 3, 0, 120, 1

    SetNotes sld, "Build: a test is a short YAML file - no Java project, no compile step, no driver setup." & vbCr & _
        "Maestro Studio shows the app live: click an element and get the test step." & vbCr & _
        "Run: Maestro waits for the screen to be ready by itself (no hard-coded sleeps) and needs no Appium server." & vbCr & _
        "It tolerates flaky UI, so fewer runs fail and need a re-run."
End Sub

'=====================================================================
'  SLIDE 4 - LIVE DEMO (video in a phone frame)
'=====================================================================
Private Sub Slide4_Demo(pres As Presentation)
    Dim sld As Slide, dot As Shape, hdr As Shape, sub1 As Shape
    Dim b1 As Shape, b2 As Shape, b3 As Shape
    Dim vid As Shape, frm As Shape, ph As Shape, play As Shape, tri As Shape, hint As Shape
    Dim base As Single
    Set sld = NewSlide(pres)

    ' Left column: LIVE DEMO header + badges
    Set dot = Shp(sld, msoShapeOval, 50, 128, 18, 18, C_RED)
    AddGlow dot, C_RED, 8
    Set hdr = Txt(sld, "LIVE DEMO", 78, 115, 260, 44, 30, C_INK, True, ppAlignLeft)
    Set sub1 = Txt(sld, "Login Flow", 50, 162, 280, 32, 20, C_TEXT2, False, ppAlignLeft)
    Set b1 = Chip(sld, 48, 230, 280, 64, "phone", "Real Android Device", C_RED)
    Set b2 = Chip(sld, 48, 310, 280, 64, "watch", RUN_TIME & " per Run", C_RED)
    Set b3 = Chip(sld, 48, 390, 280, 64, "check", "Passed", C_GREEN)

    ' Right: video (portrait -> phone frame, landscape -> screen frame)
    Set vid = InsertVideo(sld)
    If vid Is Nothing Then
        Set ph = Phone(sld, 495, 22, 250, 496, RGB(16, 16, 20))
        Set play = Shp(sld, msoShapeOval, 580, 230, 80, 80, C_RED)
        Set tri = Shp(sld, msoShapeIsoscelesTriangle, 610, 252, 30, 36, C_WHITE)
        tri.Rotation = 90
        Set hint = Txt(sld, "Insert demo video here", 520, 330, 200, 24, 12, RGB(170, 170, 180))
        Set frm = Grp(sld, ph, play, tri, hint)
    ElseIf vid.Height >= vid.Width Then
        Set frm = Phone(sld, 495, 22, 250, 496, RGB(16, 16, 20))
        FitInto vid, 507, 50, 226, 440
        vid.ZOrder msoBringToFront
    Else
        Set frm = Shp(sld, msoShapeRoundedRectangle, 340, 112, 580, 336, C_PHONE)
        frm.Adjustments(1) = 0.04
        AddShadow frm
        FitInto vid, 352, 124, 556, 312
        vid.ZOrder msoBringToFront
    End If

    ' Animations
    Anim sld, dot, msoAnimEffectZoom, 3, 0, 0.4
    Anim sld, hdr, msoAnimEffectFly, 2, 0, 0.6, msoAnimDirectionLeft
    Anim sld, sub1, msoAnimEffectFade, 2, 0.3, 0.6
    Anim sld, frm, msoAnimEffectRiseUp, 2, 0.2, 0.8
    If vid Is Nothing Then
        Anim sld, b1, msoAnimEffectRiseUp, 3, 0, 0.5
        base = 0
    Else
        Anim sld, vid, msoAnimEffectFade, 2, 1, 0.3
        PlayVideo sld, vid
        Anim sld, b1, msoAnimEffectRiseUp, 2, 0.4, 0.5
        base = 0.4
    End If
    Anim sld, b2, msoAnimEffectRiseUp, 2, base + 0.3, 0.5
    Anim sld, b3, msoAnimEffectRiseUp, 2, base + 0.6, 0.5
    Pulse sld, dot, 2, 0, 135, 30

    SetNotes sld, "Play the login demo." & vbCr & _
        "Our real login test running on a real Android device on LambdaTest." & vbCr & _
        "Every run gives a video, device logs and a JUnit report." & vbCr & _
        RUN_TIME & " = average of our 4 passed cloud runs (40, 45, 51 and 52 sec)."
End Sub

'=====================================================================
'  SLIDE 5 - NO NEW TOOLS (Maestro runs on our LambdaTest)
'=====================================================================
Private Sub Slide5_Tools(pres As Presentation)
    Dim sld As Slide, ttl As Shape
    Dim mCard As Shape, mPill As Shape, lCard As Shape, lPill As Shape, arrow As Shape, lbl As Shape
    Dim c1 As Shape, c2 As Shape, c3 As Shape
    Set sld = NewSlide(pres)
    Set ttl = SlideTitle(sld, "No New Tools. No Migration.")

    ' Maestro (left) runs on LambdaTest (right)
    Set mCard = ToolCard(sld, 60, 118, "bolt", "Maestro", "Open-Source Test Tool")
    Set mPill = Pill(sld, 240, 318, 120, "FREE", C_RED_TINT, C_RED, False)
    Set lCard = ToolCard(sld, 540, 118, "cloud", "LambdaTest", "HyperExecute  " & ChrW(183) & "  Real Devices")
    Set lPill = Pill(sld, 720, 318, 190, "ALREADY USING", C_GREEN_TINT, C_GREEN, True)
    Set lbl = Txt(sld, "runs on", 420, 192, 120, 24, 15, C_TEXT2, True)
    Set arrow = Shp(sld, msoShapeRightArrow, 436, 221, 88, 44, C_RED)

    ' What stays the same
    Set c1 = Chip(sld, 65, 418, 260, 70, "cloud", "Same LambdaTest Account", C_RED)
    Set c2 = Chip(sld, 350, 418, 260, 70, "retry", "Same CI Pipeline", C_RED)
    Set c3 = Chip(sld, 635, 418, 260, 70, "people", "Same QA Team", C_RED)

    ' Animations: what we already have first, then Maestro plugs in
    Anim sld, ttl, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, lCard, msoAnimEffectRiseUp, 3, 0, 0.6
    Anim sld, lPill, msoAnimEffectZoom, 3, 0, 0.35
    Pulse sld, lPill, 3, 0, 112, 1
    Anim sld, mCard, msoAnimEffectRiseUp, 1, 0, 0.6
    Anim sld, mPill, msoAnimEffectZoom, 3, 0, 0.35
    Anim sld, arrow, msoAnimEffectWipe, 3, 0, 0.5, msoAnimDirectionLeft
    Anim sld, lbl, msoAnimEffectFade, 2, 0.2, 0.4
    Pulse sld, arrow, 3, 0, 115, 2
    Anim sld, c1, msoAnimEffectRiseUp, 1, 0, 0.5
    Anim sld, c2, msoAnimEffectRiseUp, 2, 0.25, 0.5
    Anim sld, c3, msoAnimEffectRiseUp, 2, 0.5, 0.5

    SetNotes sld, "We already use LambdaTest. Maestro runs directly on LambdaTest HyperExecute:" & vbCr & _
        "same account, same real devices, same dashboard and reports." & vbCr & _
        "Maestro itself is free and open source." & vbCr & _
        "Nothing to migrate: the Selenium suite keeps running as it is, and the same QA team writes the Maestro tests." & vbCr & _
        "(Before saying 'no extra cost', confirm HyperExecute is part of our current LambdaTest plan.)"
End Sub

'=====================================================================
'  SLIDE 6 - PLUGS INTO OUR CI PIPELINE
'=====================================================================
Private Sub Slide6_CI(pres As Presentation)
    Dim sld As Slide, ttl As Shape
    Dim n1 As Shape, n2 As Shape, n3 As Shape, n4 As Shape
    Dim a1 As Shape, a2 As Shape, a3 As Shape
    Dim br As Shape, mae As Shape, newTag As Shape, mg As Shape, cap As Shape
    Dim c1 As Shape, c2 As Shape, c3 As Shape
    Set sld = NewSlide(pres)
    Set ttl = SlideTitle(sld, "Plugs Into Our " & CI_TOOL & " Pipeline")

    ' Existing pipeline (grey)
    Set n1 = PipeNode(sld, 130, 215, "commit", "Commit")
    Set n2 = PipeNode(sld, 330, 215, "gear", "Build")
    Set n3 = PipeNode(sld, 590, 215, "code", "Selenium Tests")
    Set n4 = PipeNode(sld, 830, 215, "up", "Release")
    Set a1 = Ln(sld, 172, 215, 288, 215, C_GREY, 2.5, True)
    Set a2 = Ln(sld, 372, 215, 548, 215, C_GREY, 2.5, True)
    Set a3 = Ln(sld, 632, 215, 788, 215, C_GREY, 2.5, True)

    ' New Maestro stage (red), branching off and merging back
    Set br = PathLine(sld, Array(440, 215, 440, 385, 496, 385), C_RED, 3, True)
    Set mae = Shp(sld, msoShapeRoundedRectangle, 500, 355, 180, 60, C_RED)
    mae.Adjustments(1) = 0.5
    SetText mae, "Maestro Tests", 18, C_WHITE, True
    AddShadow mae
    Set newTag = Shp(sld, msoShapeRoundedRectangle, 648, 342, 48, 22, C_INK)
    newTag.Adjustments(1) = 0.5
    SetText newTag, "NEW", 10, C_WHITE, True
    Set mg = PathLine(sld, Array(684, 385, 740, 385, 740, 224), C_RED, 3, True)
    Set cap = Txt(sld, "on LambdaTest HyperExecute", 460, 420, 260, 20, 12, C_TEXT2, True)

    ' Chips
    Set c1 = Chip(sld, 77, 455, 250, 64, "term", "1 Command", C_RED)
    Set c2 = Chip(sld, 355, 455, 250, 64, "cloud", "Real Cloud Devices", C_RED)
    Set c3 = Chip(sld, 633, 455, 250, 64, "bars", "Reports in CI", C_RED)

    ' Animations: pipeline draws left to right
    Anim sld, ttl, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, n1, msoAnimEffectZoom, 3, 0, 0.35
    Anim sld, a1, msoAnimEffectWipe, 3, 0, 0.3, msoAnimDirectionLeft
    Anim sld, n2, msoAnimEffectZoom, 3, 0, 0.35
    Anim sld, a2, msoAnimEffectWipe, 3, 0, 0.3, msoAnimDirectionLeft
    Anim sld, n3, msoAnimEffectZoom, 3, 0, 0.35
    Anim sld, a3, msoAnimEffectWipe, 3, 0, 0.3, msoAnimDirectionLeft
    Anim sld, n4, msoAnimEffectZoom, 3, 0, 0.35
    ' Maestro drops in
    Anim sld, br, msoAnimEffectWipe, 1, 0, 0.5, msoAnimDirectionUp
    Anim sld, mae, msoAnimEffectBounce, 3, 0, 0.9
    Anim sld, newTag, msoAnimEffectZoom, 3, 0, 0.3
    Anim sld, cap, msoAnimEffectFade, 2, 0, 0.4
    Anim sld, mg, msoAnimEffectWipe, 3, 0, 0.5, msoAnimDirectionLeft
    Pulse sld, n4, 3, 0, 112, 1
    ' Chips
    Anim sld, c1, msoAnimEffectRiseUp, 1, 0, 0.5
    Anim sld, c2, msoAnimEffectRiseUp, 2, 0.25, 0.5
    Anim sld, c3, msoAnimEffectRiseUp, 2, 0.5, 0.5

    SetNotes sld, "Our pipeline stays as it is. We add one stage next to the Selenium tests." & vbCr & _
        "That stage runs one command against our LambdaTest account:" & vbCr & _
        "./hyperexecute --user <user> --key <access key> --config .lambdatest/hyperexecute.yaml" & vbCr & _
        "Tests run on real devices in the LambdaTest cloud - no device lab to maintain." & vbCr & _
        "Results come back as JUnit reports, so CI shows pass/fail like any other test stage."
End Sub

'=====================================================================
'  SLIDE 7 - PROGRESS & NEXT STEPS
'=====================================================================
Private Sub Slide7_Progress(pres As Presentation)
    Dim sld As Slide, ttl As Shape, baseLine As Shape, prog As Shape
    Dim m1 As Shape, m2 As Shape, m3 As Shape, m4 As Shape
    Dim d1 As Shape, d2 As Shape, nx As Shape
    Set sld = NewSlide(pres)
    Set ttl = SlideTitle(sld, "Progress & Next Steps")

    Set baseLine = Shp(sld, msoShapeRoundedRectangle, 120, 286, 720, 8, RGB(232, 234, 239))
    baseLine.Adjustments(1) = 0.5
    Set prog = Shp(sld, msoShapeRoundedRectangle, 120, 286, 350, 8, C_GREEN)
    prog.Adjustments(1) = 0.5

    Set m1 = Milestone(sld, 160, 290, "check", "Login Flow", True)
    Set m2 = Milestone(sld, 373, 290, "check", "Coupon Flow", True)
    Set m3 = Milestone(sld, 586, 290, "route", "More Core Flows", False)
    Set m4 = Milestone(sld, 800, 290, "retry", "Every Build in CI", False)

    Set d1 = Pill(sld, 160, 212, 84, "DONE", C_GREEN_TINT, C_GREEN, False)
    Set d2 = Pill(sld, 373, 212, 84, "DONE", C_GREEN_TINT, C_GREEN, False)
    Set nx = Pill(sld, 586, 212, 84, "NEXT", C_RED, C_WHITE, False)

    ' Animations
    Anim sld, ttl, msoAnimEffectWipe, 3, 0, 0.6, msoAnimDirectionLeft
    Anim sld, baseLine, msoAnimEffectWipe, 3, 0, 1.2, msoAnimDirectionLeft
    Anim sld, m1, msoAnimEffectZoom, 3, 0, 0.45
    Anim sld, d1, msoAnimEffectBounce, 3, 0, 0.6
    Anim sld, m2, msoAnimEffectZoom, 3, 0, 0.45
    Anim sld, d2, msoAnimEffectBounce, 3, 0, 0.6
    Anim sld, prog, msoAnimEffectWipe, 3, 0, 0.8, msoAnimDirectionLeft
    Anim sld, m3, msoAnimEffectZoom, 1, 0, 0.4
    Anim sld, nx, msoAnimEffectBounce, 3, 0, 0.6
    Anim sld, m4, msoAnimEffectZoom, 3, 0.15, 0.4
    Pulse sld, nx, 3, 0, 115, 2

    SetNotes sld, "Done: login and coupon flows are automated and passing on real Android devices on LambdaTest." & vbCr & _
        "Next: automate the rest of our core user journeys." & vbCr & _
        "Then: run the full set on every build in CI, so every release is checked automatically."
End Sub

'=====================================================================
'  SLIDE 8 - SUMMARY + ASK + QUESTIONS
'=====================================================================
Private Sub Slide8_Summary(pres As Presentation)
    Dim sld As Slide, t1 As Shape, t2 As Shape, t3 As Shape, t4 As Shape
    Dim ask As Shape, qs As Shape, ty As Shape
    Set sld = NewSlide(pres)

    Set t1 = Tile(sld, 58, 90, "doc", "Simple Tests", C_RED)
    Set t2 = Tile(sld, 274, 90, "bolt", "Faster Build & Run", C_RED)
    Set t3 = Tile(sld, 490, 90, "watch", RUN_TIME & " per Run", C_RED)
    Set t4 = Tile(sld, 706, 90, "cloud", "No New Tools", C_RED)

    Set ask = Shp(sld, msoShapeRoundedRectangle, 130, 305, 700, 58, C_RED)
    ask.Adjustments(1) = 0.5
    SetText ask, "Next: more core flows + run them on every build", 20, C_WHITE, True
    AddShadow ask

    Set qs = Txt(sld, "Questions?", 180, 385, 600, 70, 54, C_INK, True)
    Set ty = Txt(sld, "Thank you", 180, 455, 600, 30, 20, C_TEXT2)

    Anim sld, t1, msoAnimEffectSwivel, 3, 0, 0.6
    Anim sld, t2, msoAnimEffectSwivel, 2, 0.2, 0.6
    Anim sld, t3, msoAnimEffectSwivel, 2, 0.4, 0.6
    Anim sld, t4, msoAnimEffectSwivel, 2, 0.6, 0.6
    Anim sld, ask, msoAnimEffectWipe, 1, 0, 0.6, msoAnimDirectionLeft
    Pulse sld, ask, 3, 0, 105, 1
    Anim sld, qs, msoAnimEffectZoom, 3, 0.2, 0.6
    Anim sld, ty, msoAnimEffectFade, 3, 0, 0.6

    SetNotes sld, "Recap: simpler tests, faster to build and run, " & RUN_TIME & _
        " per login run on real devices, and no new tools." & vbCr & _
        "Ask: approve automating more core flows with Maestro and adding the CI stage." & vbCr & vbCr & _
        "Likely questions:" & vbCr & _
        "- Cost? Maestro is free and open source; it runs on our existing LambdaTest account " & _
        "(confirm HyperExecute is in our plan)." & vbCr & _
        "- What happens to the Selenium tests? They keep running. Nothing has to be rewritten." & vbCr & _
        "- Learning curve? Tests are plain YAML (slide 2); the same QA team can write them." & vbCr & _
        "- Complex logic? Maestro supports JavaScript steps for things YAML alone cannot do."
End Sub

'=====================================================================
'  BUILDING BLOCKS
'=====================================================================
Private Function NewSlide(pres As Presentation, Optional ByVal withLogo As Boolean = True) As Slide
    Dim sld As Slide
    Set sld = pres.Slides.Add(pres.Slides.Count + 1, ppLayoutBlank)
    sld.FollowMasterBackground = msoFalse
    sld.Background.Fill.Solid
    sld.Background.Fill.ForeColor.RGB = C_BG
    Blob sld, 640, -230, 520, C_RED, 0.94
    Blob sld, -240, 300, 480, C_GREY, 0.9
    If withLogo Then AddLogo sld, 792, 34, 120, 38, True
    On Error Resume Next
    sld.SlideShowTransition.EntryEffect = ppEffectFadeSmoothly
    sld.SlideShowTransition.Duration = 0.8
    pres.Windows(1).View.GotoSlide sld.SlideIndex
    On Error GoTo 0
    Set NewSlide = sld
End Function

Private Sub Blob(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal d As Single, _
                 ByVal c As Long, ByVal tr As Single)
    Dim s As Shape
    Set s = Shp(sld, msoShapeOval, x, y, d, d, c, -1, 0, tr)
    On Error Resume Next
    s.SoftEdge.Radius = 100
End Sub

Private Function SlideTitle(sld As Slide, ByVal s As String) As Shape
    Dim bar As Shape, t As Shape
    Set bar = Shp(sld, msoShapeRoundedRectangle, 48, 38, 7, 40, C_RED)
    bar.Adjustments(1) = 0.5
    Set t = Txt(sld, s, 68, 32, 700, 52, 32, C_INK, True, ppAlignLeft)
    Set SlideTitle = Grp(sld, bar, t)
End Function

Private Function Shp(sld As Slide, ByVal t As MsoAutoShapeType, ByVal x As Single, ByVal y As Single, _
                     ByVal w As Single, ByVal h As Single, ByVal fillC As Long, _
                     Optional ByVal lineC As Long = -1, Optional ByVal lineW As Single = 1, _
                     Optional ByVal transp As Single = 0) As Shape
    Dim s As Shape
    Set s = sld.Shapes.AddShape(t, x, y, w, h)
    If fillC < 0 Then
        s.Fill.Visible = msoFalse
    Else
        s.Fill.Visible = msoTrue
        s.Fill.Solid
        s.Fill.ForeColor.RGB = fillC
        s.Fill.Transparency = transp
    End If
    If lineC < 0 Then
        s.Line.Visible = msoFalse
    Else
        s.Line.Visible = msoTrue
        s.Line.ForeColor.RGB = lineC
        s.Line.Weight = lineW
    End If
    s.Shadow.Visible = msoFalse
    Set Shp = Named(s)
End Function

Private Function Txt(sld As Slide, ByVal s As String, ByVal x As Single, ByVal y As Single, _
                     ByVal w As Single, ByVal h As Single, ByVal sz As Single, ByVal c As Long, _
                     Optional ByVal bold As Boolean = False, _
                     Optional ByVal align As PpParagraphAlignment = ppAlignCenter, _
                     Optional ByVal fnt As String = "") As Shape
    Dim t As Shape
    Set t = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    With t.TextFrame
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeNone
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = s
        .TextRange.ParagraphFormat.Alignment = align
        If Len(fnt) = 0 Then .TextRange.Font.Name = FONT_MAIN Else .TextRange.Font.Name = fnt
        .TextRange.Font.Size = sz
        .TextRange.Font.Color.RGB = c
        If bold Then .TextRange.Font.Bold = msoTrue Else .TextRange.Font.Bold = msoFalse
    End With
    t.Top = y
    t.Height = h
    Set Txt = Named(t)
End Function

Private Sub SetText(s As Shape, ByVal t As String, ByVal sz As Single, ByVal c As Long, _
                    Optional ByVal bold As Boolean = True, _
                    Optional ByVal align As PpParagraphAlignment = ppAlignCenter)
    With s.TextFrame
        .WordWrap = msoTrue
        .MarginLeft = 6
        .MarginRight = 6
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = t
        .TextRange.ParagraphFormat.Alignment = align
        .TextRange.Font.Name = FONT_MAIN
        .TextRange.Font.Size = sz
        .TextRange.Font.Color.RGB = c
        If bold Then .TextRange.Font.Bold = msoTrue Else .TextRange.Font.Bold = msoFalse
    End With
End Sub

Private Function Ln(sld As Slide, ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, _
                    ByVal y2 As Single, ByVal c As Long, ByVal wt As Single, _
                    Optional ByVal arrow As Boolean = False) As Shape
    Dim s As Shape
    Set s = sld.Shapes.AddLine(x1, y1, x2, y2)
    s.Line.ForeColor.RGB = c
    s.Line.Weight = wt
    If arrow Then s.Line.EndArrowheadStyle = msoArrowheadTriangle
    Set Ln = Named(s)
End Function

' pts = Array(x1, y1, x2, y2, x3, y3, ...)
Private Function PathLine(sld As Slide, pts As Variant, ByVal c As Long, ByVal wt As Single, _
                          Optional ByVal arrow As Boolean = True) As Shape
    Dim ff As FreeformBuilder, i As Long, s As Shape
    Set ff = sld.Shapes.BuildFreeform(msoEditingAuto, pts(0), pts(1))
    For i = 2 To UBound(pts) - 1 Step 2
        ff.AddNodes msoSegmentLine, msoEditingAuto, pts(i), pts(i + 1)
    Next i
    Set s = ff.ConvertToShape
    s.Fill.Visible = msoFalse
    s.Line.Visible = msoTrue
    s.Line.ForeColor.RGB = c
    s.Line.Weight = wt
    If arrow Then s.Line.EndArrowheadStyle = msoArrowheadTriangle
    s.Shadow.Visible = msoFalse
    Set PathLine = Named(s)
End Function

Private Function CheckMark(sld As Slide, ByVal cx As Single, ByVal cy As Single, ByVal sz As Single, _
                           ByVal c As Long, ByVal wt As Single) As Shape
    Set CheckMark = PathLine(sld, Array(cx - sz * 0.5, cy, cx - sz * 0.15, cy + sz * 0.35, _
                                        cx + sz * 0.5, cy - sz * 0.38), c, wt, False)
End Function

Private Function CheckBadge(sld As Slide, ByVal cx As Single, ByVal cy As Single, ByVal d As Single) As Shape
    Dim o As Shape, k As Shape
    Set o = Shp(sld, msoShapeOval, cx - d / 2, cy - d / 2, d, d, C_GREEN)
    AddGlow o, C_GREEN, d * 0.16
    Set k = CheckMark(sld, cx, cy + d * 0.03, d * 0.46, C_WHITE, d * 0.1)
    Set CheckBadge = Grp(sld, o, k)
End Function

Private Function Phone(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                       ByVal h As Single, ByVal screenC As Long) As Shape
    Dim body As Shape, scr As Shape, notch As Shape
    Set body = Shp(sld, msoShapeRoundedRectangle, x, y, w, h, C_PHONE, RGB(70, 70, 80), 2)
    body.Adjustments(1) = 0.14
    AddShadow body
    Set scr = Shp(sld, msoShapeRoundedRectangle, x + 12, y + 28, w - 24, h - 56, screenC)
    scr.Adjustments(1) = 0.06
    Set notch = Shp(sld, msoShapeRoundedRectangle, x + w / 2 - 25, y + 11, 50, 7, RGB(80, 80, 92))
    notch.Adjustments(1) = 0.5
    Set Phone = Grp(sld, body, scr, notch)
End Function

Private Function Chip(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                      ByVal kind As String, ByVal label As String, ByVal accent As Long) As Shape
    Dim bg As Shape, circ As Shape, ic As Shape, t As Shape, d As Single
    Set bg = Shp(sld, msoShapeRoundedRectangle, x, y, w, h, C_WHITE, C_LINE, 1)
    bg.Adjustments(1) = 0.22
    AddShadow bg
    d = h * 0.62
    Set circ = Shp(sld, msoShapeOval, x + 16, y + (h - d) / 2, d, d, Tint(accent, 0.86))
    Set ic = DrawIcon(sld, kind, x + 16 + d / 2, y + h / 2, d * 0.55, accent)
    Set t = Txt(sld, label, x + 16 + d + 14, y, w - d - 40, h, 17, C_INK, True, ppAlignLeft)
    Set Chip = Grp(sld, bg, circ, ic, t)
End Function

Private Function Tile(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal kind As String, _
                      ByVal label As String, ByVal accent As Long) As Shape
    Dim bg As Shape, bar As Shape, o As Shape, ic As Shape, t As Shape
    Set bg = Shp(sld, msoShapeRoundedRectangle, x, y, 196, 190, C_WHITE, C_LINE, 1)
    bg.Adjustments(1) = 0.08
    AddShadow bg
    Set bar = Shp(sld, msoShapeRectangle, x + 20, y, 156, 4, accent)
    Set o = Shp(sld, msoShapeOval, x + 62, y + 28, 72, 72, Tint(accent, 0.86))
    Set ic = DrawIcon(sld, kind, x + 98, y + 64, 34, accent)
    Set t = Txt(sld, label, x + 12, y + 112, 172, 64, 21, C_INK, True)
    Set Tile = Grp(sld, bg, bar, o, ic, t)
End Function

Private Function ToolCard(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal kind As String, _
                          ByVal heading As String, ByVal subtitle As String) As Shape
    Dim bg As Shape, o As Shape, ic As Shape, t1 As Shape, t2 As Shape
    Set bg = Shp(sld, msoShapeRoundedRectangle, x, y, 360, 250, C_WHITE, C_LINE, 1)
    bg.Adjustments(1) = 0.08
    AddShadow bg
    Set o = Shp(sld, msoShapeOval, x + 140, y + 22, 80, 80, C_RED_TINT)
    Set ic = DrawIcon(sld, kind, x + 180, y + 62, 40, C_RED)
    Set t1 = Txt(sld, heading, x + 20, y + 112, 320, 38, 28, C_INK, True)
    Set t2 = Txt(sld, subtitle, x + 20, y + 152, 320, 24, 15, C_TEXT2)
    Set ToolCard = Grp(sld, bg, o, ic, t1, t2)
End Function

Private Function Pill(sld As Slide, ByVal cx As Single, ByVal y As Single, ByVal w As Single, _
                      ByVal label As String, ByVal fillC As Long, ByVal textC As Long, _
                      ByVal withCheck As Boolean) As Shape
    Dim p As Shape, k As Shape
    Set p = Shp(sld, msoShapeRoundedRectangle, cx - w / 2, y, w, 30, fillC)
    p.Adjustments(1) = 0.5
    SetText p, label, 13, textC, True
    If withCheck Then
        Set k = CheckMark(sld, cx - w / 2 + 22, y + 15, 13, textC, 2.5)
        Set Pill = Grp(sld, p, k)
    Else
        Set Pill = p
    End If
End Function

Private Function PipeNode(sld As Slide, ByVal cx As Single, ByVal cy As Single, _
                          ByVal kind As String, ByVal label As String) As Shape
    Dim o As Shape, ic As Shape, t As Shape
    Set o = Shp(sld, msoShapeOval, cx - 38, cy - 38, 76, 76, C_WHITE, C_GREY, 2)
    AddShadow o
    Set ic = DrawIcon(sld, kind, cx, cy, 30, C_INK)
    Set t = Txt(sld, label, cx - 80, cy + 46, 160, 26, 15, C_TEXT2, True)
    Set PipeNode = Grp(sld, o, ic, t)
End Function

Private Function Milestone(sld As Slide, ByVal cx As Single, ByVal cy As Single, ByVal kind As String, _
                           ByVal label As String, ByVal isDone As Boolean) As Shape
    Dim o As Shape, ic As Shape, t As Shape
    If isDone Then
        Set o = Shp(sld, msoShapeOval, cx - 34, cy - 34, 68, 68, C_GREEN)
        AddGlow o, C_GREEN, 10
        Set ic = CheckMark(sld, cx, cy + 2, 30, C_WHITE, 6)
        Set t = Txt(sld, label, cx - 90, cy + 50, 180, 30, 18, C_INK, True)
    Else
        Set o = Shp(sld, msoShapeOval, cx - 34, cy - 34, 68, 68, C_WHITE, C_RED, 3)
        AddShadow o
        Set ic = DrawIcon(sld, kind, cx, cy, 28, C_RED)
        Set t = Txt(sld, label, cx - 90, cy + 50, 180, 30, 18, C_TEXT2, True)
    End If
    Set Milestone = Grp(sld, o, ic, t)
End Function

'---------------------------------------------------------------------
'  Icons drawn from plain shapes (no image files needed)
'---------------------------------------------------------------------
Private Function DrawIcon(sld As Slide, ByVal kind As String, ByVal cx As Single, ByVal cy As Single, _
                          ByVal sz As Single, ByVal c As Long) As Shape
    Dim p1 As Shape, p2 As Shape, p3 As Shape, p4 As Shape
    Select Case kind
    Case "doc"
        Set p1 = Shp(sld, msoShapeFoldedCorner, cx - sz * 0.38, cy - sz * 0.5, sz * 0.76, sz, c)
        Set p2 = Shp(sld, msoShapeRectangle, cx - sz * 0.24, cy - sz * 0.25, sz * 0.48, sz * 0.07, C_WHITE)
        Set p3 = Shp(sld, msoShapeRectangle, cx - sz * 0.24, cy - sz * 0.07, sz * 0.48, sz * 0.07, C_WHITE)
        Set p4 = Shp(sld, msoShapeRectangle, cx - sz * 0.24, cy + sz * 0.11, sz * 0.3, sz * 0.07, C_WHITE)
        Set DrawIcon = Grp(sld, p1, p2, p3, p4)
    Case "bolt"
        Set DrawIcon = Shp(sld, msoShapeLightningBolt, cx - sz * 0.4, cy - sz * 0.5, sz * 0.8, sz, c)
    Case "eye"
        Set p1 = Shp(sld, msoShapeOval, cx - sz * 0.55, cy - sz * 0.3, sz * 1.1, sz * 0.6, -1, c, 2.5)
        Set p2 = Shp(sld, msoShapeOval, cx - sz * 0.17, cy - sz * 0.17, sz * 0.34, sz * 0.34, c)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "gear"
        Set p1 = Shp(sld, msoShapeGear6, cx - sz * 0.5, cy - sz * 0.5, sz, sz, c)
        Set p2 = Shp(sld, msoShapeOval, cx - sz * 0.16, cy - sz * 0.16, sz * 0.32, sz * 0.32, C_WHITE)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "cloud"
        Set DrawIcon = Shp(sld, msoShapeCloud, cx - sz * 0.6, cy - sz * 0.38, sz * 1.2, sz * 0.76, c)
    Case "bars"
        Set p1 = Shp(sld, msoShapeRectangle, cx - sz * 0.45, cy + sz * 0.1, sz * 0.24, sz * 0.4, c)
        Set p2 = Shp(sld, msoShapeRectangle, cx - sz * 0.12, cy - sz * 0.15, sz * 0.24, sz * 0.65, c)
        Set p3 = Shp(sld, msoShapeRectangle, cx + sz * 0.21, cy - sz * 0.5, sz * 0.24, sz, c)
        Set DrawIcon = Grp(sld, p1, p2, p3)
    Case "term"
        Set p1 = Shp(sld, msoShapeRoundedRectangle, cx - sz * 0.55, cy - sz * 0.42, sz * 1.1, sz * 0.84, -1, c, 2)
        Set p2 = Txt(sld, ">_", cx - sz * 0.42, cy - sz * 0.3, sz * 0.9, sz * 0.6, sz * 0.45, c, True, ppAlignLeft, FONT_CODE)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "hourglass"
        Set DrawIcon = Shp(sld, msoShapeFlowchartCollate, cx - sz * 0.32, cy - sz * 0.5, sz * 0.64, sz, c)
    Case "server"
        Set p1 = Shp(sld, msoShapeRoundedRectangle, cx - sz * 0.45, cy - sz * 0.45, sz * 0.9, sz * 0.38, -1, c, 2)
        Set p2 = Shp(sld, msoShapeRoundedRectangle, cx - sz * 0.45, cy + sz * 0.07, sz * 0.9, sz * 0.38, -1, c, 2)
        Set p3 = Ln(sld, cx - sz * 0.55, cy + sz * 0.55, cx + sz * 0.55, cy - sz * 0.55, C_INK, 3)
        Set DrawIcon = Grp(sld, p1, p2, p3)
    Case "retry"
        Set DrawIcon = Shp(sld, msoShapeCircularArrow, cx - sz * 0.5, cy - sz * 0.5, sz, sz, c)
    Case "phone"
        Set p1 = Shp(sld, msoShapeRoundedRectangle, cx - sz * 0.3, cy - sz * 0.5, sz * 0.6, sz, -1, c, 2.5)
        Set p2 = Shp(sld, msoShapeOval, cx - sz * 0.06, cy + sz * 0.3, sz * 0.12, sz * 0.12, c)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "watch"
        Set p1 = Shp(sld, msoShapeOval, cx - sz * 0.42, cy - sz * 0.34, sz * 0.84, sz * 0.84, -1, c, 2.5)
        Set p2 = Shp(sld, msoShapeRectangle, cx - sz * 0.1, cy - sz * 0.52, sz * 0.2, sz * 0.1, c)
        Set p3 = Ln(sld, cx, cy + sz * 0.08, cx + sz * 0.2, cy - sz * 0.12, c, 2.5)
        Set DrawIcon = Grp(sld, p1, p2, p3)
    Case "people"
        Set p1 = Shp(sld, msoShapeOval, cx - sz * 0.2, cy - sz * 0.5, sz * 0.4, sz * 0.4, c)
        Set p2 = Shp(sld, msoShapeFlowchartTerminator, cx - sz * 0.42, cy - sz * 0.02, sz * 0.84, sz * 0.48, c)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "code"
        Set DrawIcon = Txt(sld, "</>", cx - sz * 0.8, cy - sz * 0.5, sz * 1.6, sz, sz * 0.75, c, True, ppAlignCenter, FONT_CODE)
    Case "commit"
        Set p1 = Ln(sld, cx - sz * 0.6, cy, cx + sz * 0.6, cy, c, 3)
        Set p2 = Shp(sld, msoShapeOval, cx - sz * 0.25, cy - sz * 0.25, sz * 0.5, sz * 0.5, C_WHITE, c, 3)
        Set DrawIcon = Grp(sld, p1, p2)
    Case "up"
        Set DrawIcon = Shp(sld, msoShapeUpArrow, cx - sz * 0.35, cy - sz * 0.5, sz * 0.7, sz, c)
    Case "route"
        Set p1 = PathLine(sld, Array(cx - sz * 0.44, cy + sz * 0.36, cx, cy - sz * 0.1, _
                                     cx + sz * 0.45, cy - sz * 0.35), c, 2.5, False)
        Set p2 = Shp(sld, msoShapeOval, cx - sz * 0.55, cy + sz * 0.25, sz * 0.22, sz * 0.22, c)
        Set p3 = Shp(sld, msoShapeOval, cx - sz * 0.11, cy - sz * 0.21, sz * 0.22, sz * 0.22, c)
        Set p4 = Shp(sld, msoShapeOval, cx + sz * 0.34, cy - sz * 0.46, sz * 0.22, sz * 0.22, c)
        Set DrawIcon = Grp(sld, p1, p2, p3, p4)
    Case Else ' "check"
        Set DrawIcon = CheckMark(sld, cx, cy, sz, c, sz * 0.14)
    End Select
End Function

'---------------------------------------------------------------------
'  Animation helpers
'  trig: 1 = key moment (waits for click when AUTO_PLAY = False)
'        2 = with previous
'        3 = after previous
'---------------------------------------------------------------------
Private Function Anim(sld As Slide, s As Shape, ByVal fx As MsoAnimEffect, ByVal trig As Long, _
                      Optional ByVal dly As Single = 0, Optional ByVal dur As Single = 0.5, _
                      Optional ByVal dirn As Long = -1, Optional ByVal extra As Long = 0, _
                      Optional ByVal v1 As Single = 0, Optional ByVal v2 As Single = 0) As Effect
    Dim tr As MsoAnimTriggerType, e As Effect, f As Variant, i As Long
    If trig = 2 Then
        tr = msoAnimTriggerWithPrevious
    ElseIf trig = 1 And Not AUTO_PLAY Then
        tr = msoAnimTriggerOnPageClick
    Else
        tr = msoAnimTriggerAfterPrevious
    End If
    Set e = AddOne(sld, s, fx, tr, dly, dur, dirn, extra, v1, v2)
    ' Parts that could not be grouped move together with their leader
    f = Followers(s.Name)
    If IsArray(f) Then
        For i = LBound(f) To UBound(f)
            AddOne sld, sld.Shapes(CStr(f(i))), fx, msoAnimTriggerWithPrevious, dly, dur, dirn, extra, v1, v2
        Next i
    End If
    Set Anim = e
End Function

' extra: 0 = plain, 1 = pulse (v1 = grow %, v2 = repeats), 2 = spin (v1 = degrees)
Private Function AddOne(sld As Slide, s As Shape, ByVal fx As MsoAnimEffect, ByVal tr As MsoAnimTriggerType, _
                        ByVal dly As Single, ByVal dur As Single, ByVal dirn As Long, _
                        ByVal extra As Long, ByVal v1 As Single, ByVal v2 As Single) As Effect
    Dim e As Effect
    On Error Resume Next
    Set e = sld.TimeLine.MainSequence.AddEffect(s, fx, msoAnimateLevelNone, tr)
    If e Is Nothing And extra = 0 Then
        ' effect not supported here: use a simple fade instead
        Err.Clear
        Set e = sld.TimeLine.MainSequence.AddEffect(s, msoAnimEffectFade, msoAnimateLevelNone, tr)
    End If
    If e Is Nothing Then
        gAnimFail = gAnimFail + 1
        Exit Function
    End If
    e.Timing.Duration = dur
    e.Timing.TriggerDelayTime = dly
    If dirn >= 0 Then e.EffectParameters.Direction = dirn
    If extra = 1 Then
        e.Behaviors(1).ScaleEffect.ByX = v1
        e.Behaviors(1).ScaleEffect.ByY = v1
        e.Timing.AutoReverse = msoTrue
        e.Timing.RepeatCount = v2
    ElseIf extra = 2 Then
        e.Behaviors(1).RotationEffect.By = v1
        e.Timing.Decelerate = 0.7
    End If
    On Error GoTo 0
    Set AddOne = e
End Function

Private Sub Pulse(sld As Slide, s As Shape, ByVal trig As Long, Optional ByVal dly As Single = 0, _
                  Optional ByVal pct As Single = 115, Optional ByVal reps As Long = 1)
    Anim sld, s, msoAnimEffectGrowShrink, trig, dly, 0.35, -1, 1, pct, reps
End Sub

Private Sub Spin(sld As Slide, s As Shape, ByVal trig As Long, ByVal dur As Single, ByVal deg As Single)
    Anim sld, s, msoAnimEffectSpin, trig, 0, dur, -1, 2, deg
End Sub

'---------------------------------------------------------------------
'  Look helpers
'---------------------------------------------------------------------
Private Sub AddGlow(s As Shape, ByVal c As Long, ByVal r As Single)
    On Error Resume Next
    s.Glow.Color.RGB = c
    s.Glow.Radius = r
    s.Glow.Transparency = 0.65
End Sub

Private Sub AddShadow(s As Shape)
    On Error Resume Next
    With s.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = RGB(0, 0, 0)
        .Transparency = 0.88
        .OffsetX = 0
        .OffsetY = 4
        .Blur = 14
    End With
End Sub

Private Function HexColor(ByVal h As String, ByVal fallback As Long) As Long
    On Error GoTo Bad
    h = Replace(h, "#", "")
    HexColor = RGB(CLng("&H" & Mid(h, 1, 2)), CLng("&H" & Mid(h, 3, 2)), CLng("&H" & Mid(h, 5, 2)))
    Exit Function
Bad:
    HexColor = fallback
End Function

' Mix a colour with white: amt 0 = same colour, 1 = white
Private Function Tint(ByVal c As Long, ByVal amt As Single) As Long
    Dim r As Long, g As Long, b As Long
    r = c Mod 256
    g = (c \ 256) Mod 256
    b = (c \ 65536) Mod 256
    Tint = RGB(r + (255 - r) * amt, g + (255 - g) * amt, b + (255 - b) * amt)
End Function

Private Function AddLogo(sld As Slide, ByVal x As Single, ByVal y As Single, ByVal maxW As Single, _
                         ByVal maxH As Single, ByVal alignRight As Boolean) As Shape
    Dim p As Shape
    If Len(LOGO_PATH) = 0 Or gLogoFailed Then Exit Function
    On Error Resume Next
    Set p = sld.Shapes.AddPicture(LOGO_PATH, msoFalse, msoTrue, x, y)
    If p Is Nothing Then
        gLogoFailed = True
        gNote = gNote & vbCr & vbCr & "The logo could not be inserted (" & Err.Description & _
                "). Insert it yourself (Insert > Picture)."
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    p.LockAspectRatio = msoTrue
    If p.Width / p.Height > maxW / maxH Then
        p.Width = maxW
    Else
        p.Height = maxH
    End If
    If alignRight Then p.Left = x + maxW - p.Width Else p.Left = x
    p.Top = y + (maxH - p.Height) / 2
    Set AddLogo = Named(p)
End Function

'---------------------------------------------------------------------
'  Video helpers
'---------------------------------------------------------------------
Private Function InsertVideo(sld As Slide) As Shape
    Dim v As Shape
    If Len(DEMO_VIDEO_PATH) = 0 Then
        gNote = gNote & vbCr & vbCr & "Slide 4: no video path set. Insert your demo video " & _
                "(Insert > Video) and drag it onto the phone screen."
        Exit Function
    End If
    On Error Resume Next
    Set v = sld.Shapes.AddMediaObject2(DEMO_VIDEO_PATH, msoFalse, msoTrue, 0, 0)
    If v Is Nothing Then
        gNote = gNote & vbCr & vbCr & "Slide 4: the video could not be inserted (" & Err.Description & _
                "). Insert it yourself (Insert > Video) and drag it onto the phone screen."
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0
    Set InsertVideo = Named(v)
End Function

Private Sub FitInto(v As Shape, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    v.LockAspectRatio = msoTrue
    If v.Width / v.Height > w / h Then
        v.Width = w
    Else
        v.Height = h
    End If
    v.Left = x + (w - v.Width) / 2
    v.Top = y + (h - v.Height) / 2
End Sub

Private Sub PlayVideo(sld As Slide, v As Shape)
    Dim e As Effect
    On Error Resume Next
    Set e = sld.TimeLine.MainSequence.AddEffect(v, msoAnimEffectMediaPlay, msoAnimateLevelNone, _
                                                msoAnimTriggerAfterPrevious)
    If e Is Nothing Then
        Err.Clear
        v.AnimationSettings.PlaySettings.PlayOnEntry = msoTrue
    End If
End Sub

'---------------------------------------------------------------------
'  Code samples for slide 2
'---------------------------------------------------------------------
Private Function CodeLine(sld As Slide, ByVal s As String, ByVal x As Single, ByVal y As Single, _
                          ByVal w As Single, ByVal h As Single, ByVal sz As Single, _
                          ByVal keyC As Long, ByVal valC As Long) As Shape
    Dim t As Shape, p As Long
    Set t = Txt(sld, s, x, y, w, h, sz, valC, True, ppAlignLeft, FONT_CODE)
    p = InStr(1, s, ":")
    If p > 0 Then t.TextFrame.TextRange.Characters(1, p).Font.Color.RGB = keyC
    If s = "---" Then t.TextFrame.TextRange.Font.Color.RGB = C_GREY
    Set CodeLine = t
End Function

Private Function JavaSample() As String
    Dim s As String
    s = "// + 14 import lines"
    AddLn s, "public class LoginTest {"
    AddLn s, "  private AndroidDriver driver;"
    AddLn s, "  private WebDriverWait wait;"
    AddLn s, ""
    AddLn s, "  @BeforeMethod"
    AddLn s, "  public void setUp() throws Exception {"
    AddLn s, "    UiAutomator2Options options = new UiAutomator2Options()"
    AddLn s, "        .setPlatformName(`Android`)"
    AddLn s, "        .setAppPackage(`" & APP_ID & "`)"
    AddLn s, "        .setAppActivity(`.MainActivity`)"
    AddLn s, "        .setNoReset(false);"
    AddLn s, "    driver = new AndroidDriver("
    AddLn s, "        new URL(`http://127.0.0.1:4723`), options);"
    AddLn s, "    wait = new WebDriverWait(driver, Duration.ofSeconds(30));"
    AddLn s, "  }"
    AddLn s, ""
    AddLn s, "  @Test"
    AddLn s, "  public void loginWithPassword() {"
    AddLn s, "    WebElement email = wait.until(ExpectedConditions"
    AddLn s, "        .elementToBeClickable(AppiumBy.androidUIAutomator("
    AddLn s, "        `new UiScrollable(new UiSelector().scrollable(true))`"
    AddLn s, "        + `.scrollIntoView(new UiSelector().text(\`Email address\`))`)));"
    AddLn s, "    email.click();"
    AddLn s, "    email.sendKeys(EMAIL);"
    AddLn s, "    driver.hideKeyboard();"
    AddLn s, "    wait.until(ExpectedConditions.elementToBeClickable("
    AddLn s, "        AppiumBy.xpath(`//*[@text='I know my password']`))).click();"
    AddLn s, "    WebElement password = wait.until(ExpectedConditions"
    AddLn s, "        .elementToBeClickable(AppiumBy.xpath(`//*[@text='Password']`)));"
    AddLn s, "    password.click();"
    AddLn s, "    password.sendKeys(PASSWORD);"
    AddLn s, "    driver.hideKeyboard();"
    AddLn s, "    wait.until(ExpectedConditions.elementToBeClickable("
    AddLn s, "        AppiumBy.xpath(`//*[@text='Sign in']`))).click();"
    AddLn s, "  }"
    AddLn s, ""
    AddLn s, "  @AfterMethod"
    AddLn s, "  public void tearDown() {"
    AddLn s, "    if (driver != null) driver.quit();"
    AddLn s, "  }"
    AddLn s, "}"
    JavaSample = Q(s)
End Function

Private Sub AddLn(ByRef s As String, ByVal t As String)
    s = s & vbCr & t
End Sub

' Backtick -> double quote (keeps the code samples readable)
Private Function Q(ByVal s As String) As String
    Q = Replace(s, "`", Chr(34))
End Function

'---------------------------------------------------------------------
'  Shape naming + grouping
'---------------------------------------------------------------------
Private Function Named(s As Shape) As Shape
    gCount = gCount + 1
    s.Name = "mx" & gCount
    Set Named = s
End Function

Private Function Grp(sld As Slide, ParamArray parts() As Variant) As Shape
    Dim arr() As Variant, i As Long
    ReDim arr(0 To UBound(parts))
    For i = 0 To UBound(parts)
        arr(i) = parts(i).Name
    Next i
    Set Grp = GrpNames(sld, arr)
End Function

' Groups the named shapes. PowerPoint for Mac sometimes refuses
' ShapeRange.Group, so this tries, in order:
'   1. Shapes.Range(names).Group
'   2. selecting the shapes in the window and grouping the selection
'   3. no group: the first shape becomes the "leader" and the others
'      copy every animation given to it (see Anim), so it still
'      looks like one object in the slide show.
Private Function GrpNames(sld As Slide, arr As Variant) As Shape
    Dim allNames As Variant, g As Shape
    allNames = ExpandNames(arr)
    If gGroupMode <> 3 Then Set g = TryGroup(sld, allNames)
    If Not g Is Nothing Then
        Set GrpNames = Named(g)
    Else
        gGroupMode = 3
        Set GrpNames = MakeLeader(sld, allNames)
    End If
End Function

Private Function TryGroup(sld As Slide, names As Variant) As Shape
    Dim g As Shape
    If gGroupMode <= 1 Then
        On Error Resume Next
        Set g = sld.Shapes.Range(names).Group
        On Error GoTo 0
        If Not g Is Nothing Then
            gGroupMode = 1
            Set TryGroup = g
            Exit Function
        End If
    End If
    Set g = GroupBySelection(sld, names)
    If Not g Is Nothing Then gGroupMode = 2
    Set TryGroup = g
End Function

Private Function GroupBySelection(sld As Slide, names As Variant) As Shape
    Dim w As DocumentWindow, i As Long
    On Error GoTo Nope
    Set w = sld.Parent.Windows(1)
    w.Activate
    w.View.GotoSlide sld.SlideIndex
    For i = LBound(names) To UBound(names)
        If i = LBound(names) Then
            sld.Shapes(CStr(names(i))).Select msoTrue
        Else
            sld.Shapes(CStr(names(i))).Select msoFalse
        End If
    Next i
    Set GroupBySelection = w.Selection.ShapeRange.Group
    Exit Function
Nope:
    Set GroupBySelection = Nothing
End Function

Private Function MakeLeader(sld As Slide, names As Variant) As Shape
    Dim lead As String, rest() As Variant, i As Long, n As Long
    lead = CStr(names(LBound(names)))
    n = UBound(names) - LBound(names)
    If n > 0 Then
        ReDim rest(0 To n - 1)
        For i = 1 To n
            rest(i - 1) = names(LBound(names) + i)
        Next i
        On Error Resume Next
        gFollow.Remove lead
        On Error GoTo 0
        gFollow.Add rest, lead
    End If
    Set MakeLeader = sld.Shapes(lead)
End Function

' Names plus the followers of any name that leads an ungrouped set
Private Function ExpandNames(arr As Variant) As Variant
    Dim outArr() As Variant, n As Long, i As Long, j As Long, f As Variant
    ReDim outArr(0 To 7)
    For i = LBound(arr) To UBound(arr)
        AddTo outArr, n, arr(i)
        f = Followers(CStr(arr(i)))
        If IsArray(f) Then
            For j = LBound(f) To UBound(f)
                AddTo outArr, n, f(j)
            Next j
        End If
    Next i
    ReDim Preserve outArr(0 To n - 1)
    ExpandNames = outArr
End Function

Private Sub AddTo(ByRef outArr() As Variant, ByRef n As Long, ByVal v As Variant)
    If n > UBound(outArr) Then ReDim Preserve outArr(0 To n * 2)
    outArr(n) = v
    n = n + 1
End Sub

Private Function Followers(ByVal nm As String) As Variant
    Followers = Empty
    On Error Resume Next
    Followers = gFollow(nm)
End Function

Private Sub SetNotes(sld As Slide, ByVal s As String)
    On Error Resume Next
    sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = s
End Sub
