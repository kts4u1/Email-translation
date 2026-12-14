Attribute VB_Name = "DNRequestAuto"
'===============================================================================
' DN Request ÀÚµ¿ º¯È¯ (Outlook ¸ÅÅ©·Î)
'
' ¿£Áö´Ï¾îÀÇ ÆÄÆ® ¿äÃ» ¸ÞÀÏ(Á¦¸ñ ¿¹: "MR / CM / º´¿ø / DN 1°³ / Part Order 1°³")ÀÌ µµÂøÇÏ¸é
' UPS¡¤SCM ÆÀ¿¡ º¸³¾ [DN Request] ¸ÞÀÏÀ» ¸¸µé¾î "º¸³»±â Á÷Àü" »óÅÂ·Î ¶ç¿î´Ù.
' ¸ÞÀÏÀ» ÀÚµ¿À¸·Î º¸³»Áö´Â ¾Ê´Â´Ù. ³»¿ëÀ» È®ÀÎÇÑ µÚ [º¸³»±â]´Â Á÷Á¢ ´©¸¥´Ù.
'
'   ¼³Á¤            : DNRequestConfig ¸ðµâ
'   ÀÌº¥Æ® ¿¬°á     : ThisOutlookSession ¿¡ ThisOutlookSession.txt ³»¿ëÀ» ºÙ¿© ³Ö±â
'   ¼öµ¿ ½ÇÇà       : DNRequest_ConvertSelected  (¼±ÅÃÇÏ°Å³ª ¿­¾î µÐ ¿äÃ» ¸ÞÀÏ º¯È¯)
'   ¼³Ä¡ È®ÀÎ       : DNRequest_SelfTest         (¿¹½Ã µ¥ÀÌÅÍ·Î ÃÊ¾È ¶ç¿ì±â)
'
' º¯È¯ ±ÔÄ¢Àº ºê¶ó¿ìÀú¿ë º¯È¯±â(converter.js)¿Í °°´Ù.
'===============================================================================
Option Explicit

Private Const APP_TITLE As String = "DN Request ÀÚµ¿ º¯È¯"
Private Const REG_APP As String = "DNRequestAuto"
Private Const OL_MAIL As Long = 43
Private Const OL_INSPECTOR As Long = 35

' ¿øº»¿¡ ¾ø¾î ºñ¿ö µÐ Work order: ÃÊ¾È¿¡¼­ ¹øÈ£¸¸ ÀÌ¾î¼­ Àûµµ·Ï "WO-" ¸¸ ³ÖÀ½ (MR ¹øÈ£¡¤¿¬¶ôÃ³´Â ºñ¿ö µÒ)
Private Const PH_WO As String = "WO-"

Private Const FONT_CSS As String = "'¸¼Àº °íµñ','Malgun Gothic',Arial,sans-serif"
' ÇÑ±Û ±Û²Ã±îÁö °íÁ¤ (Word ´Â ÇÑ±Û ±Û²ÃÀ» µû·Î Á¤ÇÔ. ¾È ÇÏ¸é ±¼¸² µîÀ¸·Î ¹Ù²ñ)
Private Const FONT_KO As String = "'¸¼Àº °íµñ'"

' 12NC(12ÀÚ¸® ºÎÇ° ¹øÈ£) / ¼ö·® Ç¥±â / "¾øÀ½" Ç¥±â / ÈÞ´ëÆù ¹øÈ£
Private Const NC_PATTERN As String = "(^|[^0-9])([0-9]{4})[ \-.]?([0-9]{3})[ \-.]?([0-9]{5})(?![0-9])"
Private Const QTY_START_PATTERN As String = "^[ \t]*(?:[-\u2013\u2014:,][ \t]*)?[(\[]?[ \t]*(?:q'?ty[ \t]*[:=]?[ \t]*)?(?:[x\u00D7*][ \t]*)?(\d{1,3})(?:[ \t]*(?:°³|ea|pcs?|sets?|units?)(?![A-Za-z])\.?|(?=[ \t]*(?:$|[)\],;/])))[ \t]*[)\]]?"
Private Const QTY_END_PATTERN As String = "(?:^|[ \t,(\[])(?:[x\u00D7*][ \t]*(\d{1,3})|(\d{1,3})[ \t]*(?:°³|ea|pcs?|sets?|units?)(?![A-Za-z])\.?)[ \t]*[)\]]?[ \t]*$"
Private Const NONE_PATTERN As String = "^(?:-+|x|n/?a|none|¾øÀ½|ÇØ´ç\s*¾øÀ½|¹«)$"
Private Const PHONE_PATTERN As String = "(0\d{1,2})[-.\s]?(\d{3,4})[-.\s]?(\d{4})(?!\d)"


'===============================================================================
' 1. Outlook ÀÌº¥Æ®¿¡¼­ ºÎ¸£´Â ÇÁ·Î½ÃÀú
'===============================================================================

' Application_NewMailEx ¿¡¼­ È£Ãâ: »õ·Î µµÂøÇÑ ¸ÞÀÏ¸¶´Ù È®ÀÎ
Public Sub DNRequest_OnNewMail(ByVal EntryIDCollection As String)
    Dim ids As Variant, i As Long, itm As Object
    ids = Split(EntryIDCollection, ",")
    For i = 0 To UBound(ids)
        Set itm = Nothing
        On Error Resume Next
        Set itm = Application.Session.GetItemFromID(Trim(CStr(ids(i))))
        On Error GoTo 0
        If Not (itm Is Nothing) Then DNRequest_HandleIncoming itm
    Next
End Sub

' ¹ÞÀº ¸ÞÀÏ ÇÑ Åë Ã³¸®: ¿äÃ» ¸ÞÀÏÀÌ¸é DN Request ÃÊ¾ÈÀ» ¶ç¿î´Ù
Public Sub DNRequest_HandleIncoming(ByVal itm As Object)
    On Error GoTo Failed
    If Not CFG_AUTO_ENABLED Then Exit Sub
    If itm.Class <> OL_MAIL Then Exit Sub
    If Not IsRequestMail(itm) Then Exit Sub
    If HasCategory(itm, CFG_MARK_CATEGORY) Then Exit Sub
    MarkProcessed itm
    CreateDraft itm, True
    Exit Sub
Failed:
    Debug.Print APP_TITLE & ": " & Err.Description
End Sub

' °øÀ¯ »ç¼­ÇÔÀ» °¨½ÃÇÒ ¶§ ThisOutlookSession ÀÇ Application_Startup ¿¡¼­ È£Ãâ
Public Function DNRequest_SharedInboxItems() As Object
    Dim rcp As Object, fld As Object
    Set DNRequest_SharedInboxItems = Nothing
    If CFG_SHARED_MAILBOX = "" Then Exit Function
    On Error Resume Next
    Set rcp = Application.Session.CreateRecipient(CFG_SHARED_MAILBOX)
    rcp.Resolve
    If rcp.Resolved Then Set fld = Application.Session.GetSharedDefaultFolder(rcp, 6)
    If Not (fld Is Nothing) Then Set DNRequest_SharedInboxItems = fld.Items
End Function

' Application_ItemSend ¿¡¼­ È£Ãâ: Á¦¸ñÀÇ Work order(WO- µÚ ¹øÈ£)³ª MR ¹øÈ£(³¡ÀÇ + µÚ)°¡ ºó DN Request ¸¦ º¸³»·Á ÇÏ¸é ÇÑ ¹ø ´õ È®ÀÎ
Public Sub DNRequest_CheckBeforeSend(ByVal itm As Object, ByRef Cancel As Boolean)
    Dim subj As String, body As String, oldStyle As Boolean, answer As Long
    On Error Resume Next
    If itm.Class <> OL_MAIL Then Exit Sub
    subj = itm.Subject
    body = itm.Body
    oldStyle = InStr(1, subj, "[DN Request]", vbTextCompare) > 0
    ' DN Request ¸ÞÀÏ: ¿¹Àü Á¦¸ñ ¾ç½ÄÀÌ°Å³ª º»¹®¿¡ Ç¥ ¸Ó¸®±Û(Order/DN, Work order)ÀÌ ÀÖÀ½
    If Not oldStyle And (InStr(1, body, "Order/DN", vbTextCompare) = 0 Or InStr(1, body, "Work order", vbTextCompare) = 0) Then Exit Sub
    If RxTest("WO-(?!\d)", subj & vbLf & body) Or (oldStyle And RxTest("\+\s*$", subj)) Then
        answer = MsgBox("Work order ¹øÈ£°¡ ºñ¾î ÀÖ½À´Ï´Ù (WO- ¸¸ ÀÖÀ½)." & vbLf & "Work order / MR ¹øÈ£ / ¿¬¶ôÃ³¸¦ È®ÀÎÇÏ¼¼¿ä." & vbLf & vbLf & "±×·¡µµ º¸³¾±î¿ä?", vbYesNo + vbExclamation + vbDefaultButton2, APP_TITLE)
        If answer <> vbYes Then Cancel = True
    End If
End Sub


'===============================================================================
' 2. Á÷Á¢ ½ÇÇàÇÏ´Â ¸ÅÅ©·Î (ºü¸¥ ½ÇÇà µµ±¸ ¸ðÀ½¿¡ Ãß°¡ÇØ µÎ¸é ÆíÇÔ)
'===============================================================================

' ¼±ÅÃÇÑ(¶Ç´Â ¿­¾î µÐ) ¿äÃ» ¸ÞÀÏÀ» DN Request ·Î º¯È¯
Public Sub DNRequest_ConvertSelected()
    Dim win As Object, itm As Object, cnt As Long
    Set win = Application.ActiveWindow
    If win Is Nothing Then Exit Sub
    If win.Class = OL_INSPECTOR Then
        Set itm = win.CurrentItem
        If itm.Class = OL_MAIL Then
            CreateDraft itm, False
            cnt = 1
        End If
    Else
        For Each itm In win.Selection
            If itm.Class = OL_MAIL Then
                CreateDraft itm, False
                cnt = cnt + 1
            End If
        Next
    End If
    If cnt = 0 Then MsgBox "º¯È¯ÇÒ ¿äÃ» ¸ÞÀÏÀ» ¼±ÅÃÇÏ¼¼¿ä.", vbInformation, APP_TITLE
End Sub

' ¼³Ä¡ È®ÀÎ: ¿¹½Ã µ¥ÀÌÅÍ(°¡»óÀÇ °ª)·Î ÃÊ¾ÈÀ» ¶ç¿î´Ù. ¹Þ´Â »ç¶÷Àº ³ÖÁö ¾Ê´Â´Ù
Public Sub DNRequest_SelfTest()
    Dim rows As Object, m As Object, s As String
    s = "Engineer" & vbTab & "È«±æµ¿" & vbLf & _
        "Hospital" & vbTab & "ÇÑºû´ëº´¿ø Ingenia 3.0T CX" & vbLf & _
        "Call type (CM/CA/NEMO)" & vbTab & "CM" & vbLf & _
        "DN type (2H/4H/NDAM...)" & vbTab & "NDAM" & vbLf & _
        "DN location" & vbTab & "ÇÑºû´ëº´¿ø 7 µ¿ 1 Ãþ MRI ½Ç" & vbLf & _
        "DN 12NC - Qty" & vbTab & "FRU, DS HEAD 32 CH 3.0T - 453530335876  1 °³" & vbLf & _
        "Order - Qty" & vbTab & "FRU, DS HEAD 32 CH 3.0T - 453530335876  1 °³"
    Set rows = NewList()
    AddTextRows rows, s
    Set m = BuildModel(rows, "MR / CM / ÇÑºû´ëº´¿ø / DN 1°³ / Part Order 1°³")
    m("wo") = "WO-10000001"
    m("caseNo") = "800000001"
    If m("phone") = "" Then m("phone") = "010-0000-0000"
    ShowDraft m, False, "[Å×½ºÆ®] "
    MsgBox "¿¹½Ã µ¥ÀÌÅÍ·Î ÃÊ¾ÈÀ» ¶ç¿ü½À´Ï´Ù. (º¸³»Áö ¸»°í ´ÝÀ¸¼¼¿ä)" & vbLf & vbLf & _
        "½ÇÁ¦ ¸ÞÀÏÀÇ ¹Þ´Â »ç¶÷: " & JoinList(RenderRecipients(CFG_TO, m)) & vbLf & _
        "½ÇÁ¦ ¸ÞÀÏÀÇ ÂüÁ¶: " & JoinList(RenderRecipients(CFG_CC, m)), vbInformation, APP_TITLE
End Sub


'===============================================================================
' 3. ¿äÃ» ¸ÞÀÏ ÆÇº° / ÃÊ¾È ¸¸µé±â
'===============================================================================

Private Function IsRequestMail(ByVal itm As Object) As Boolean
    Dim subj As String
    IsRequestMail = False
    subj = itm.Subject
    If CFG_SKIP_REPLIES Then
        If RxTest("^\s*(re|fw|fwd|È¸½Å|Àü´Þ)\s*[:\uFF1A]", subj) Then Exit Function
    End If
    If ParseSubject(subj) Is Nothing Then Exit Function
    If Not RxTest("12\s*NC|order\s*[-\u2013\u2014~]?\s*q'?ty", itm.Body) Then Exit Function
    If CFG_MAX_AGE_HOURS > 0 Then
        If (Now - itm.ReceivedTime) * 24 > CFG_MAX_AGE_HOURS Then Exit Function
    End If
    IsRequestMail = True
End Function

Private Sub CreateDraft(ByVal src As Object, ByVal isAuto As Boolean)
    Dim m As Object, ans As String, head As String
    Set m = BuildModel(MailRows(src), src.Subject)
    If m("rows").Count = 0 Then
        If Not isAuto Then MsgBox "ÀÌ ¸ÞÀÏ¿¡¼­ ºÎÇ°(DN 12NC / Order) Á¤º¸¸¦ Ã£Áö ¸øÇß½À´Ï´Ù.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    ' ¿øº» ¾ç½Ä¿¡ ¾ø´Â °ª: Work order / MR ¹øÈ£ / ¹Þ´Â ¿£Áö´Ï¾î ÈÞ´ëÆù
    m("wo") = FindWO(src.Subject & vbLf & src.Body)
    m("senderEmail") = SenderAddress(src)
    If m("engineerEmail") = "" Then m("engineerEmail") = m("senderEmail")
    If CFG_ASK_NUMBERS Then
        head = "[" & m("hospital") & "] " & m("engineer") & " / ºÎÇ° " & m("rows").Count & "°Ç" & vbLf & vbLf
        If m("wo") = "" Then m("wo") = Trim(InputBox(head & "Work order ¹øÈ£¸¦ ÀÔ·ÂÇÏ¼¼¿ä." & vbLf & "(ºñ¿ö µÎ¸é " & PH_WO & " ¸¸ ³ÖÀ½)", APP_TITLE))
        m("caseNo") = Trim(InputBox(head & "MR ¹øÈ£ (º»¹® Ã¹ ÁÙ¡¤Á¦¸ñ ³¡ ¹øÈ£)¸¦ ÀÔ·ÂÇÏ¼¼¿ä." & vbLf & "(ºñ¿ö µÎ¸é ºñ¿ö µÒ)", APP_TITLE))
        If m("phone") = "" Then
            ans = Trim(InputBox(head & m("engineer") & " ´ÔÀÇ ÈÞ´ëÆù ¹øÈ£¸¦ ÀÔ·ÂÇÏ¼¼¿ä." & vbLf & "(ÀÔ·ÂÇÑ ¹øÈ£´Â ´ÙÀ½ºÎÅÍ ÀÚµ¿À¸·Î ¾¹´Ï´Ù)", APP_TITLE))
            If ans <> "" Then
                m("phone") = FormatPhone(ans)
                If NormKey(m("engineer")) <> "" Then SaveSetting REG_APP, "EngineerPhone", NormKey(m("engineer")), m("phone")
            End If
        End If
    End If
    ShowDraft m, True, ""
End Sub

' »õ ¸ÞÀÏ Ã¢À» ¶ç¿î´Ù (º¸³»Áö ¾ÊÀ½). ±âº» ¼­¸íÀÌ ÀÖÀ¸¸é º»¹®Àº ¼­¸í À§¿¡ ³Ö´Â´Ù
Private Function ShowDraft(ByVal m As Object, ByVal withRecipients As Boolean, ByVal subjectPrefix As String) As Object
    Dim mail As Object
    Set mail = Application.CreateItem(0)
    If withRecipients Then
        AddRecipients mail, RenderRecipients(CFG_TO, m), 1
        AddRecipients mail, RenderRecipients(CFG_CC, m), 2
    End If
    mail.Subject = subjectPrefix & RenderSubject(m)
    mail.Display
    InsertBody mail, RenderHtml(m)
    If withRecipients Then
        On Error Resume Next
        mail.Recipients.ResolveAll
        On Error GoTo 0
    End If
    Set ShowDraft = mail
End Function

Private Sub AddRecipients(ByVal mail As Object, ByVal list As Object, ByVal recipType As Long)
    Dim i As Long, rcp As Object
    For i = 0 To list.Count - 1
        Set rcp = mail.Recipients.Add(RecipientAddress(CStr(list(i))))
        rcp.Type = recipType
    Next
End Sub

' "Ç¥½Ã ÀÌ¸§ <¸ÞÀÏ ÁÖ¼Ò>" ´Â ¸ÞÀÏ ÁÖ¼Ò¸¸ ³Ö´Â´Ù (Outlook ÀÌ ÁÖ¼Ò·Ï¿¡¼­ Ã£¾Æ ÀÌ¸§À» º¸¿© ÁÜ)
Private Function RecipientAddress(ByVal v As String) As String
    Dim mc As Object
    Set mc = NewRegex("<\s*([^<>\s@]+@[^<>\s]+)\s*>\s*$").Execute(v)
    If mc.Count > 0 Then
        RecipientAddress = mc(0).SubMatches(0)
    Else
        RecipientAddress = Trim(v)
    End If
End Function

Private Sub InsertBody(ByVal mail As Object, ByVal html As String)
    Dim cur As String, p As Long, q As Long
    cur = mail.HTMLBody
    p = InStr(1, cur, "<body", vbTextCompare)
    If p > 0 Then q = InStr(p, cur, ">")
    If q > 0 Then
        mail.HTMLBody = Left(cur, q) & html & "<br>" & Mid(cur, q + 1)
    Else
        mail.HTMLBody = html & cur
    End If
End Sub

' ¿äÃ» ¸ÞÀÏÀ» º¸³½ »ç¶÷ÀÇ ¸ÞÀÏ ÁÖ¼Ò (ÂüÁ¶¿ë)
Private Function SenderAddress(ByVal src As Object) As String
    Dim addr As String, xu As Object
    addr = ""
    On Error Resume Next
    Set xu = src.Sender.GetExchangeUser()
    If Not (xu Is Nothing) Then addr = xu.PrimarySmtpAddress
    If addr = "" Then
        If InStr(1, src.SenderEmailAddress, "@") > 0 Then addr = src.SenderEmailAddress
    End If
    If addr = "" Then addr = src.SenderName
    On Error GoTo 0
    SenderAddress = addr
End Function

Private Function HasCategory(ByVal itm As Object, ByVal cat As String) As Boolean
    HasCategory = False
    If cat = "" Then Exit Function
    If InStr(1, itm.Categories, cat, vbTextCompare) > 0 Then HasCategory = True
End Function

Private Sub MarkProcessed(ByVal itm As Object)
    If CFG_MARK_CATEGORY = "" Then Exit Sub
    On Error Resume Next
    If itm.Categories = "" Then
        itm.Categories = CFG_MARK_CATEGORY
    Else
        itm.Categories = itm.Categories & ", " & CFG_MARK_CATEGORY
    End If
    itm.Save
    On Error GoTo 0
End Sub


'===============================================================================
' 4. ¸ÞÀÏ º»¹® ¡æ Çà/Ä­
'===============================================================================

Private Function MailRows(ByVal src As Object) As Object
    Dim rows As Object, html As String
    Set rows = NewList()
    html = src.HTMLBody
    If InStr(1, html, "<td", vbTextCompare) > 0 Then
        ' HTML À» ¸ø ÀÐÀ¸¸é ¾Æ·¡ÀÇ ÅØ½ºÆ® º»¹®À¸·Î ´ë½Å ÀÐ´Â´Ù
        On Error Resume Next
        AddHtmlRows rows, html
        On Error GoTo 0
    End If
    If rows.Count = 0 Then AddTextRows rows, src.Body
    Set MailRows = rows
End Function

' HTML Ç¥ÀÇ °¢ ÇàÀ» Ä­ ¹è¿­·Î. ·¹ÀÌ¾Æ¿ô¿ë ¹Ù±ù Ç¥(¾È¿¡ Ç¥°¡ µç Ä­)´Â °Ç³Ê¶Ú´Ù
Private Sub AddHtmlRows(ByVal rows As Object, ByVal html As String)
    Dim doc As Object, trs As Object, tr As Object, i As Long, j As Long, n As Long
    Dim cells As Variant, nested As Boolean
    ' Ç¥ÀÇ ±ÛÀÚ¸¸ ÇÊ¿äÇÏ¹Ç·Î ½ºÅ©¸³Æ®¡¤½ºÅ¸ÀÏ¡¤¿ÜºÎ ÀÌ¹ÌÁö ÁÖ¼Ò µîÀº Áö¿ì°í ÀÐ´Â´Ù
    html = RxReplace(html, "<!--[\s\S]*?-->", "")
    html = RxReplace(html, "<(script|style|head|title|xml|object|iframe|noscript)\b[\s\S]*?</\1\s*>", "")
    html = RxReplace(html, "<(script|style|img|link|meta|base|embed|object|iframe|frame|input|form)\b[^>]*>", "")
    html = RxReplace(html, "\s(on\w+|src|srcset|lowsrc|dynsrc|background|href|style)\s*=", " data-x=")
    Set doc = CreateObject("htmlfile")
    doc.body.innerHTML = html
    Set trs = doc.getElementsByTagName("tr")
    For i = 0 To trs.Length - 1
        Set tr = trs.Item(i)
        n = tr.cells.Length
        If n > 0 Then
            ReDim cells(0 To n - 1)
            nested = False
            For j = 0 To n - 1
                If tr.cells.Item(j).getElementsByTagName("table").Length > 0 Then nested = True
                cells(j) = "" & tr.cells.Item(j).innerText
            Next
            If Not nested Then ListAdd rows, cells
        End If
    Next
End Sub

' ÅØ½ºÆ® ¸ÞÀÏ: ÁÙ¸¶´Ù, ÅÇÀ¸·Î Ä­ ±¸ºÐ
Private Sub AddTextRows(ByVal rows As Object, ByVal txt As String)
    Dim lines As Variant, i As Long
    txt = Replace(txt, vbCrLf, vbLf)
    txt = Replace(txt, vbCr, vbLf)
    lines = Split(txt, vbLf)
    For i = 0 To UBound(lines)
        ListAdd rows, Split(CStr(lines(i)), vbTab)
    Next
End Sub


'===============================================================================
' 5. Ç×¸ñ ÀÎ½Ä (converter.js ÀÇ parseRows / parseSubject ¿Í °°Àº ±ÔÄ¢)
'===============================================================================

Private Function FieldKeys() As Variant
    FieldKeys = Array("engineer", "hospital", "equipment", "swVersion", "callType", "description", "diagnosis", _
        "priority", "dispatch", "customerEmail", "customerContact", "quote", "dnType", "dnLocation", _
        "dnParts", "orderParts", "requests")
End Function

Private Function FieldPatterns() As Variant
    FieldPatterns = Array( _
        "^engineer\b", _
        "^hospital\b", _
        "^main\s*/?\s*sn(\s*/?\s*equip)?\b", _
        "^(software|s/?w)\s*ver(sion)?\b", _
        "^call\s*type\b(\s*\([^)\t]*\)?)?", _
        "^description\b", _
        "^diagnosis\b", _
        "^priority\b(\s*\([^)\t]*\)?)?", _
        "^dispatch(\s*date)?(\s*/?\s*time)?\b(\s*\([^)\t]*\)?)?", _
        "^customer\s*e-?\s*mail(\s*address)?", _
        "^customer\s*(/\s*)?(contact|phone|tel)(\s*(number|no\.?))?", _
        "^°ßÀû¼­(\s*¿äÃ»)?(\s*(or|/)\s*x\b)?", _
        "^dn\s*type\b(\s*\([^)\t]*\)?)?", _
        "^dn\s*location\b", _
        "^dn\s*12\s*nc\b(\s*[-\u2013\u2014~]?\s*q'?ty\b)?", _
        "^(part\s*)?order\s*[-\u2013\u2014~]?\s*q'?ty\b", _
        "^¿äÃ»\s*»çÇ×")
End Function

' ¶óº§ÀÌ¸é Array(Ç×¸ñ Å°, ¶óº§ µÚ¿¡ ºÙÀº °ª), ¾Æ´Ï¸é Array("", "")
Private Function MatchField(ByVal s As String) As Variant
    Dim keys As Variant, pats As Variant, i As Long, mc As Object, after As String
    s = Trim(s)
    keys = FieldKeys()
    pats = FieldPatterns()
    For i = 0 To UBound(keys)
        Set mc = NewRegex(CStr(pats(i))).Execute(s)
        If mc.Count > 0 Then
            after = Mid(s, mc(0).Length + 1)
            ' ¶óº§ ¹Ù·Î µÚ°¡ ±ÛÀÚ¡¤¼ýÀÚ¡¤@ ·Î ÀÌ¾îÁö¸é ¶óº§ÀÌ ¾Æ´Ô (¿¹: customer@example.com)
            If Not RxTest("^[A-Za-z0-9@._]", after) Then
                MatchField = Array(CStr(keys(i)), Trim(RxReplace(after, "^[\s:|=\uFF1A]+", "")))
                Exit Function
            End If
        End If
    Next
    MatchField = Array("", "")
End Function

' Priority Ä­ÀÇ ¹ü·Ê "(1-Critical need / 2-System Down / ...)"
Private Function IsLegend(ByVal s As String) As Boolean
    Dim n As Long
    n = NewRegex("[1-5]\s*-\s*(critical|system|intermittent|scheduled)", True, True).Execute(s).Count
    IsLegend = (n >= 2) Or (n >= 1 And RxTest("[()/]", s))
End Function

Private Function IsMultiline(ByVal k As String) As Boolean
    IsMultiline = (k = "dnParts" Or k = "orderParts" Or k = "requests")
End Function

Private Function FieldValue(ByVal f As Object, ByVal k As String) As String
    FieldValue = ""
    If f.Exists(k) Then FieldValue = f(k)
End Function

Private Sub PutField(ByVal f As Object, ByVal k As String, ByVal v As String)
    If v = "" Then
        If Not f.Exists(k) Then f.Add k, ""
    ElseIf FieldValue(f, k) <> "" And IsMultiline(k) Then
        f(k) = f(k) & vbLf & v
    Else
        f(k) = v
    End If
End Sub

Private Function ParseRows(ByVal rows As Object) As Object
    Dim f As Object, i As Long, j As Long, cells As Variant, n As Long
    Dim first As String, rest As String, v As String, anyText As Boolean
    Dim hit As Variant, cur As String, awaiting As Boolean, tailText As String
    Set f = CreateObject("Scripting.Dictionary")
    For i = 0 To rows.Count - 1
        cells = rows(i)
        n = UBound(cells) - LBound(cells) + 1
        first = ""
        rest = ""
        anyText = False
        For j = LBound(cells) To UBound(cells)
            v = CleanText(CStr(cells(j)))
            If v <> "" Then anyText = True
            If j = LBound(cells) Then
                first = v
            ElseIf v <> "" Then
                If rest <> "" Then rest = rest & " "
                rest = rest & v
            End If
        Next
        If anyText Then
            hit = Array("", "")
            If first <> "" Then hit = MatchField(first)
            If hit(0) <> "" Then
                v = rest
                If v = "" And hit(1) <> "" Then
                    If Not IsLegend(CStr(hit(1))) Then v = hit(1)
                End If
                PutField f, CStr(hit(0)), v
                cur = hit(0)
                awaiting = (v = "" And n = 1)
            ElseIf n >= 2 Then
                ' Ã¹ Ä­ÀÌ ºñ¾ú°Å³ª ¹ü·ÊÀÎ Çà = º´ÇÕµÈ Ä­(rowspan)ÀÇ ÀÌ¾îÁö´Â °ª
                If first = "" Or IsLegend(first) Then
                    If cur <> "" Then
                        If FieldValue(f, cur) = "" Or IsMultiline(cur) Then PutField f, cur, rest
                    End If
                Else
                    cur = ""
                End If
                awaiting = False
            ElseIf IsLegend(first) Then
                ' "5-Scheduled Activity) 4-Intermittent Problem" Ã³·³ ¹ü·Ê ³¡¿¡ °ªÀÌ ºÙÀº °æ¿ì
                tailText = Trim(Mid(first, InStrRev(first, ")") + 1))
                If cur = "priority" And FieldValue(f, "priority") = "" And tailText <> "" Then
                    If Not IsLegend(tailText) Then PutField f, cur, tailText
                End If
            ElseIf cur <> "" And awaiting Then
                PutField f, cur, first
                awaiting = False
            ElseIf (cur = "dnParts" Or cur = "orderParts") And RxTest(NC_PATTERN, first) Then
                PutField f, cur, first
            Else
                cur = ""
            End If
        End If
    Next
    Set ParseRows = f
End Function

' ¿øº» Á¦¸ñ "MR / CM / º´¿ø / DN 1°³ / Part Order 1°³" ¡æ modality, callType, hospital, dnCount, orderCount
' ¸ÞÀÏ Á¦¸ñ ÇÑ ÁÙ: "Á¦¸ñ:" °ú ¾ÕÀÇ RE: / FW: µûÀ§¸¦ ¶¾´Ù
Private Function CleanSubject(ByVal s As String) As String
    s = OneLine(s)
    s = RxReplace(s, "^(Á¦¸ñ|subject)\s*[:\uFF1A]\s*", "")
    CleanSubject = RxReplace(s, "^((re|fw|fwd|È¸½Å|Àü´Þ)\s*[:\uFF1A]\s*)+", "")
End Function

Private Function ParseSubject(ByVal s As String) As Object
    Dim mc As Object, d As Object, tailText As String, m2 As Object, hit As Variant
    Set ParseSubject = Nothing
    s = CleanSubject(s)
    Set mc = NewRegex("^([A-Z]{2,4})\s*/\s*([A-Za-z]{2,6})\s*/\s*([^/\t]+?)\s*/(.*)$", False).Execute(s)
    If mc.Count = 0 Then Exit Function
    hit = MatchField(s)
    If hit(0) <> "" Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    d("modality") = UCase(mc(0).SubMatches(0))
    d("callType") = UCase(mc(0).SubMatches(1))
    d("hospital") = Trim(mc(0).SubMatches(2))
    tailText = mc(0).SubMatches(3)
    d("dnCount") = ""
    d("orderCount") = ""
    Set m2 = NewRegex("\bDN\s*(\d+)").Execute(tailText)
    If m2.Count > 0 Then d("dnCount") = m2(0).SubMatches(0)
    Set m2 = NewRegex("order\s*(\d+)").Execute(tailText)
    If m2.Count > 0 Then d("orderCount") = m2(0).SubMatches(0)
    Set ParseSubject = d
End Function


'===============================================================================
' 6. °ª º¯È¯ (converter.js ÀÇ parseParts / normalizeLocation µî°ú °°Àº ±ÔÄ¢)
'===============================================================================

' "FRU, DS HEAD 32 CH 3.0T - 453530335876 1 °³" ¡æ ¸ñ·Ï(partNo, desc, qty)
Private Function ParseParts(ByVal src As String) As Object
    Dim list As Object, s As String, lines As Variant, i As Long, k As Long, ln As String, carry As String
    Dim mc As Object, q As Object, pos As Long, ncLen As Long, lastPos As Long, qty As Long
    Dim partNo As String, before As String, after As String, desc As String
    Set list = NewList()
    Set ParseParts = list
    s = CleanText(src)
    If s = "" Then Exit Function
    If RxTest(NONE_PATTERN, s) Then Exit Function
    lines = Split(s, vbLf)
    For i = 0 To UBound(lines)
        ln = CStr(lines(i))
        Set mc = NewRegex(NC_PATTERN, True, True).Execute(ln)
        If mc.Count = 0 Then
            If carry <> "" Then carry = carry & " "
            carry = carry & ln
        ElseIf mc.Count = 1 Then
            pos = mc(0).FirstIndex + Len(mc(0).SubMatches(0))
            ncLen = mc(0).Length - Len(mc(0).SubMatches(0))
            partNo = mc(0).SubMatches(1) & mc(0).SubMatches(2) & mc(0).SubMatches(3)
            before = Left(ln, pos)
            after = Mid(ln, pos + ncLen + 1)
            qty = 0
            Set q = NewRegex(QTY_START_PATTERN).Execute(after)
            If q.Count > 0 Then
                qty = CLng(q(0).SubMatches(0))
                after = Mid(after, q(0).Length + 1)
            Else
                Set q = NewRegex(QTY_END_PATTERN).Execute(after)
                If q.Count > 0 Then
                    qty = CLng(q(0).SubMatches(0) & q(0).SubMatches(1))
                    after = Left(after, q(0).FirstIndex)
                End If
            End If
            If qty = 0 Then qty = 1
            AddPart list, partNo, CleanDesc(carry & " " & before & " " & after), qty
            carry = ""
        Else
            lastPos = 0
            For k = 0 To mc.Count - 1
                pos = mc(k).FirstIndex + Len(mc(k).SubMatches(0))
                ncLen = mc(k).Length - Len(mc(k).SubMatches(0))
                partNo = mc(k).SubMatches(1) & mc(k).SubMatches(2) & mc(k).SubMatches(3)
                desc = Mid(ln, lastPos + 1, pos - lastPos)
                If k = 0 Then desc = carry & " " & desc
                lastPos = pos + ncLen
                qty = 1
                Set q = NewRegex(QTY_START_PATTERN).Execute(Mid(ln, lastPos + 1))
                If q.Count > 0 Then
                    qty = CLng(q(0).SubMatches(0))
                    lastPos = lastPos + q(0).Length
                End If
                AddPart list, partNo, CleanDesc(desc), qty
            Next
            carry = ""
        End If
    Next
    If list.Count = 0 And carry <> "" Then
        Set q = NewRegex(QTY_END_PATTERN).Execute(carry)
        If q.Count > 0 Then
            AddPart list, "", CleanDesc(Left(carry, q(0).FirstIndex)), CLng(q(0).SubMatches(0) & q(0).SubMatches(1))
        Else
            AddPart list, "", CleanDesc(carry), 1
        End If
    End If
End Function

Private Sub AddPart(ByVal list As Object, ByVal partNo As String, ByVal desc As String, ByVal qty As Long)
    Dim p As Object
    Set p = CreateObject("Scripting.Dictionary")
    p("partNo") = partNo
    p("desc") = desc
    p("qty") = qty
    ListAdd list, p
End Sub

Private Function CleanDesc(ByVal s As String) As String
    s = OneLine(s)
    s = RxReplace(s, "^[\s,;/|\u2022\u00B7\-\u2013\u2014]+", "")
    s = RxReplace(s, "^\d{1,2}[.)]\s+", "")
    s = RxReplace(s, "[(\[]?\s*(12\s*nc|p/?n|part\s*(no\.?|#))\s*[:=]?\s*$", "")
    s = RxReplace(s, "[\s,;:/|\-\u2013\u2014(\[]+$", "")
    CleanDesc = Trim(s)
End Function

' "ÇÑºû´ëº´¿ø 7 µ¿ 1 Ãþ MRI ½Ç" ¡æ "ÇÑºû´ëº´¿ø 7µ¿ 1Ãþ MRI½Ç"
Private Function NormalizeLocation(ByVal s As String) As String
    s = OneLine(s)
    s = RxReplace(s, "(\d)\s+(µ¿|Ãþ|È£|°ü|º´µ¿)(?![°¡-ÆR])", "$1$2")
    s = RxReplace(s, "([A-Za-z0-9°¡-ÆR])\s+½Ç(?=$|[\s(,])", "$1" & ChrW(&HC2E4))
    s = RxReplace(s, "\s{2,}", " ")
    NormalizeLocation = Trim(s)
End Function

' "ÇÑºû´ëº´¿ø Ingenia 3.0T CX" ¡æ "ÇÑºû´ëº´¿ø" (Àåºñ ¸ðµ¨¸í ¾Õ±îÁö)
Private Function ShortHospital(ByVal s As String) As String
    Dim toks As Variant, i As Long, out As String
    s = OneLine(s)
    toks = Split(s, " ")
    out = ""
    For i = 0 To UBound(toks)
        If RxTest("^[A-Za-z0-9]", CStr(toks(i))) Then Exit For
        If out <> "" Then out = out & " "
        out = out & toks(i)
    Next
    If out = "" Then out = s
    ShortHospital = out
End Function

' "10000001" / "wo10000001" ¡æ "WO-10000001"
Private Function NormalizeWO(ByVal s As String) As String
    Dim v As String, mc As Object
    v = UCase(Replace(OneLine(s), " ", ""))
    Set mc = NewRegex("^(?:WO)?[-_#]?(\d{4,})$").Execute(v)
    If mc.Count > 0 Then
        NormalizeWO = "WO-" & mc(0).SubMatches(0)
    Else
        NormalizeWO = v
    End If
End Function

' ¸ÞÀÏ Á¦¸ñ¡¤º»¹®¿¡ WO ¹øÈ£°¡ ÀûÇô ÀÖÀ¸¸é »ç¿ë
Private Function FindWO(ByVal s As String) As String
    Dim mc As Object
    FindWO = ""
    Set mc = NewRegex("\bWO[-_ ]?(\d{6,})\b").Execute(s)
    If mc.Count > 0 Then FindWO = "WO-" & mc(0).SubMatches(0)
End Function

Private Function FormatPhone(ByVal s As String) As String
    Dim mc As Object
    Set mc = NewRegex(PHONE_PATTERN).Execute(OneLine(s))
    If mc.Count > 0 Then
        FormatPhone = mc(0).SubMatches(0) & "-" & mc(0).SubMatches(1) & "-" & mc(0).SubMatches(2)
    Else
        FormatPhone = OneLine(s)
    End If
End Function

' "È«±æµ¿ 010-1234-5678" ¡æ Array("È«±æµ¿", "010-1234-5678")
Private Function SplitNamePhone(ByVal s As String) As Variant
    Dim v As String, mc As Object, nm As String
    v = OneLine(s)
    Set mc = NewRegex(PHONE_PATTERN).Execute(v)
    If mc.Count = 0 Then
        SplitNamePhone = Array(v, "")
        Exit Function
    End If
    nm = Left(v, mc(0).FirstIndex) & " " & Mid(v, mc(0).FirstIndex + mc(0).Length + 1)
    nm = Trim(RxReplace(RxReplace(nm, "[()\[\]/,|:]", " "), "\s+", " "))
    SplitNamePhone = Array(nm, mc(0).SubMatches(0) & "-" & mc(0).SubMatches(1) & "-" & mc(0).SubMatches(2))
End Function

Private Function MapDnLevel(ByVal t As String) As String
    Dim v As String
    t = OneLine(t)
    MapDnLevel = ""
    If t = "" Then Exit Function
    v = ConfigLookup(CFG_DNLEVEL, t, 1)
    If v = "" Then v = t
    MapDnLevel = v
End Function

Private Function EngineerPhone(ByVal nm As String) As String
    Dim v As String
    v = ConfigLookup(CFG_ENGINEERS, nm, 1)
    If v = "" And NormKey(nm) <> "" Then v = GetSetting(REG_APP, "EngineerPhone", NormKey(nm), "")
    If v <> "" Then v = FormatPhone(v)
    EngineerPhone = v
End Function

' "Å°|°ª1|°ª2;Å°|°ª1|°ª2" ¼³Á¤¿¡¼­ Å°(°ø¹é¡¤´ë¼Ò¹®ÀÚ ¹«½Ã)¸¦ Ã£¾Æ col ¹øÂ° °ª (¾øÀ¸¸é "")
Private Function ConfigLookup(ByVal cfg As String, ByVal key As String, ByVal col As Long) As String
    Dim entries As Variant, parts As Variant, i As Long, k As String
    ConfigLookup = ""
    k = NormKey(key)
    If k = "" Then Exit Function
    entries = Split(cfg, ";")
    For i = 0 To UBound(entries)
        parts = Split(CStr(entries(i)), "|")
        If UBound(parts) >= col Then
            If NormKey(CStr(parts(0))) = k Then
                ConfigLookup = Trim(CStr(parts(col)))
                Exit Function
            End If
        End If
    Next
End Function

Private Function NormKey(ByVal s As String) As String
    NormKey = LCase(Replace(OneLine(s), " ", ""))
End Function


'===============================================================================
' 7. ¿äÃ» µ¥ÀÌÅÍ ¡æ DN Request Á¦¸ñ / ¼ö½ÅÀÚ / º»¹®
'===============================================================================

Private Function BuildModel(ByVal rows As Object, ByVal subjectLine As String) As Object
    Dim f As Object, subj As Object, m As Object, vars As Object, eng As Variant, list As Object
    Dim dnLevel As String, location As String, orderLevel As String, orderLocation As String
    Set f = ParseRows(rows)
    Set subj = ParseSubject(subjectLine)
    Set m = CreateObject("Scripting.Dictionary")
    m("subject") = CleanSubject(subjectLine)
    m("senderEmail") = ""
    If subj Is Nothing Then
        m("modality") = UCase(CFG_DEFAULT_MODALITY)
        m("hospital") = ShortHospital(FieldValue(f, "hospital"))
    Else
        m("modality") = subj("modality")
        m("hospital") = subj("hospital")
    End If
    eng = SplitNamePhone(FieldValue(f, "engineer"))
    m("engineer") = eng(0)
    m("phone") = eng(1)
    If m("phone") = "" Then m("phone") = EngineerPhone(CStr(eng(0)))
    m("engineerEmail") = ConfigLookup(CFG_ENGINEERS, CStr(eng(0)), 2)
    m("note") = CleanText(FieldValue(f, "requests"))
    m("wo") = ""
    m("caseNo") = ""

    dnLevel = MapDnLevel(FieldValue(f, "dnType"))
    If CFG_NORMALIZE_LOCATION Then
        location = NormalizeLocation(FieldValue(f, "dnLocation"))
    Else
        location = OneLine(FieldValue(f, "dnLocation"))
    End If
    Set vars = CreateObject("Scripting.Dictionary")
    vars("modality") = m("modality")
    orderLevel = FillTemplate(CFG_ORDER_DNLEVEL, vars)
    orderLocation = ""
    If location <> "" Then orderLocation = location & CFG_ORDER_SUFFIX

    Set list = NewList()
    AddRows list, ParseParts(FieldValue(f, "dnParts")), "DN", dnLevel, location
    AddRows list, ParseParts(FieldValue(f, "orderParts")), "Order", orderLevel, orderLocation
    m.Add "rows", list
    Set BuildModel = m
End Function

Private Sub AddRows(ByVal list As Object, ByVal parts As Object, ByVal rowType As String, ByVal dnLevel As String, ByVal location As String)
    Dim i As Long, p As Object, r As Object, desc As String
    For i = 0 To parts.Count - 1
        Set p = parts(i)
        desc = ConfigLookup(CFG_CATALOG, p("partNo"), 1)
        If desc = "" Then desc = p("desc")
        Set r = CreateObject("Scripting.Dictionary")
        r("type") = rowType
        r("partNo") = p("partNo")
        r("desc") = desc
        r("qty") = CStr(p("qty"))
        r("dnLevel") = dnLevel
        r("location") = location
        ListAdd list, r
    Next
End Sub

Private Function TemplateVars(ByVal m As Object) As Object
    Dim vars As Object
    Set vars = CreateObject("Scripting.Dictionary")
    If OneLine(m("wo")) = "" Then
        vars("wo") = PH_WO
    Else
        vars("wo") = NormalizeWO(m("wo"))
    End If
    vars("caseNo") = OneLine(m("caseNo"))
    vars("hospital") = OneLine(m("hospital"))
    vars("modality") = OneLine(m("modality"))
    vars("engineer") = OneLine(m("engineer"))
    vars("engineerEmail") = OneLine(m("engineerEmail"))
    vars("subject") = OneLine(m("subject"))
    ' ¿äÃ» ¸ÞÀÏÀ» º¸³½ »ç¶÷ (¸ð¸£¸é ¿äÃ» ¿£Áö´Ï¾î)
    vars("senderEmail") = OneLine(m("senderEmail"))
    If vars("senderEmail") = "" Then vars("senderEmail") = vars("engineerEmail")
    Set TemplateVars = vars
End Function

Private Function RenderSubject(ByVal m As Object) As String
    RenderSubject = FillTemplate(CFG_SUBJECT, TemplateVars(m))
End Function

' ¼¼¹ÌÄÝ·Ð ±¸ºÐ ¼ö½ÅÀÚ ¡æ Áßº¹ ¾ø´Â ¸ñ·Ï
Private Function RenderRecipients(ByVal tpl As String, ByVal m As Object) As Object
    Dim list As Object, seen As Object, parts As Variant, i As Long, v As String
    Set list = NewList()
    Set seen = CreateObject("Scripting.Dictionary")
    parts = Split(Replace(FillTemplate(tpl, TemplateVars(m)), vbLf, ";"), ";")
    For i = 0 To UBound(parts)
        v = Trim(CStr(parts(i)))
        If v <> "" Then
            If Not seen.Exists(LCase(v)) Then
                seen.Add LCase(v), True
                ListAdd list, v
            End If
        End If
    Next
    Set RenderRecipients = list
End Function

Private Function JoinList(ByVal list As Object) As String
    Dim i As Long, out As String
    out = ""
    For i = 0 To list.Count - 1
        If out <> "" Then out = out & "; "
        out = out & list(i)
    Next
    JoinList = out
End Function

' Ç¥¿¡ µé¾î°¥ ÃÖÁ¾ °ª (Work order¡¤¹Þ´Â»ç¶÷¡¤¿¬¶ôÃ³´Â ¸ðµç Çà¿¡ °°Àº °ª)
Private Function FinalRows(ByVal m As Object) As Object
    Dim list As Object, vars As Object, i As Long, rws As Object, src As Object, r As Object, phone As String
    Set list = NewList()
    Set vars = TemplateVars(m)
    Set rws = m("rows")
    If OneLine(m("phone")) = "" Then
        phone = ""
    Else
        phone = FormatPhone(m("phone"))
    End If
    For i = 0 To rws.Count - 1
        Set src = rws(i)
        Set r = CreateObject("Scripting.Dictionary")
        r("type") = OneLine(src("type"))
        r("partNo") = RxReplace(OneLine(src("partNo")), "\s+", "")
        r("desc") = OneLine(src("desc"))
        r("qty") = OneLine(src("qty"))
        r("wo") = vars("wo")
        r("dnLevel") = OneLine(src("dnLevel"))
        r("location") = OneLine(src("location"))
        r("receiver") = vars("engineer")
        r("phone") = phone
        ListAdd list, r
    Next
    Set FinalRows = list
End Function

Private Function RenderHtml(ByVal m As Object) As String
    Dim vars As Object, rows As Object, dnRows As Object, orderRows As Object, r As Object
    Dim out As String, heading As String, note As String, i As Long, mg As String
    Dim lines As Variant, before As Object, after As Object, target As Object
    Set vars = TemplateVars(m)
    Set rows = FinalRows(m)
    ' º»¹® ±Û (¿©·¯ ÁÙ, CFG_INTRO ¾ÈÀÇ \n ÀÌ ÁÙ¹Ù²Þ). "{Ç¥}" ¸¸ ÀÖ´Â ÁÙÀÌ Ç¥ ÀÚ¸®, ¾Æ·¡ ÁÙÀº Ç¥ ¹ØÀ¸·Î
    Set before = NewList()
    Set after = NewList()
    Set target = before
    lines = Split(Replace(Replace(Replace(CFG_INTRO, "\n", vbLf), vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For i = 0 To UBound(lines)
        If (target Is before) And RxTest("^[ \t]*\{(Ç¥|table)\}[ \t]*$", CStr(lines(i))) Then
            Set target = after
        Else
            ListAdd target, FillTemplate(CStr(lines(i)), vars)
        End If
    Next
    Set before = TrimBlankLines(before)
    Set after = TrimBlankLines(after)
    ' Ç¥ À§ ÇÑ ÁÙ(¿¹: "MR 800000001")Àº MR ¹øÈ£°¡ ºñ¾î ÀÖÀ¸¸é ³ÖÁö ¾ÊÀ½
    If vars("caseNo") = "" And InStr(1, CFG_HEADING, "{caseNo}") > 0 Then
        heading = ""
    Else
        heading = FillTemplate(CFG_HEADING, vars)
    End If
    out = "<div style=""font-family:" & FONT_CSS & ";font-size:10pt;color:#000000;"">"
    For i = 0 To before.Count - 1
        mg = "0"
        If i = before.Count - 1 Then mg = "0 0 8px 0"
        out = out & LinePara(CStr(before(i)), mg)
    Next
    If heading <> "" Then out = out & Para(HtmlEscape(heading), "0 0 8px 0", False, "")
    If CFG_SPLIT_TABLES Then
        Set dnRows = NewList()
        Set orderRows = NewList()
        For i = 0 To rows.Count - 1
            Set r = rows(i)
            If UCase(r("type")) = "ORDER" Then
                ListAdd orderRows, r
            Else
                ListAdd dnRows, r
            End If
        Next
        If dnRows.Count > 0 Then out = out & RenderTable(dnRows)
        If dnRows.Count > 0 And orderRows.Count > 0 Then out = out & "<br>"
        If orderRows.Count > 0 Then out = out & RenderTable(orderRows)
    Else
        out = out & RenderTable(rows)
    End If
    note = CleanText(m("note"))
    If note <> "" Then out = out & Para("¿äÃ»»çÇ×: " & Replace(HtmlEscape(note), vbLf, "<br>"), "10px 0 0 0", False, "")
    For i = 0 To after.Count - 1
        mg = "0"
        If i = 0 Then mg = "10px 0 0 0"
        out = out & LinePara(CStr(after(i)), mg)
    Next
    RenderHtml = out & "</div>"
End Function

' º»¹® ±Û ÇÑ ÁÙ (ºó ÁÙÀº ºó ´Ü¶ô)
Private Function LinePara(ByVal t As String, ByVal margin As String) As String
    If t = "" Then
        LinePara = Para("&nbsp;", margin, False, "")
    Else
        LinePara = Para(HtmlEscape(t), margin, False, "")
    End If
End Function

' ¾ÕµÚ ºó ÁÙÀ» »« ¸ñ·Ï
Private Function TrimBlankLines(ByVal list As Object) As Object
    Dim out As Object, first As Long, last As Long, i As Long
    Set out = NewList()
    first = 0
    last = list.Count - 1
    Do While first <= last
        If list(first) <> "" Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If list(last) <> "" Then Exit Do
        last = last - 1
    Loop
    For i = first To last
        ListAdd out, list(i)
    Next
    Set TrimBlankLines = out
End Function

Private Function RenderTable(ByVal rows As Object) As String
    Dim keys As Variant, titles As Variant, green As Variant, i As Long, j As Long
    Dim out As String, bg As String, r As Object, v As String, extra As String
    keys = Array("type", "partNo", "desc", "qty", "wo", "dnLevel", "location", "receiver", "phone")
    titles = Array("Order/DN", "Part#", "Part Desc.", "Qty", "Work order", "DN Level", "º¸³»´Â°÷", "¹Þ´Â»ç¶÷", "¿¬¶ôÃ³")
    green = Array(True, False, False, False, True, True, False, False, False)
    out = "<table class=""MsoNormalTable"" border=""1"" cellspacing=""0"" cellpadding=""0"" style=""border-collapse:collapse;border:1px solid #000000;""><tr>"
    For j = 0 To UBound(keys)
        bg = "#203864"
        If green(j) Then bg = "#548235"
        out = out & "<th bgcolor=""" & bg & """ nowrap style=""" & CellStyle() & "background:" & bg & ";white-space:nowrap;"">" & _
            Para(HtmlEscape(CStr(titles(j))), "0", True, "color:#FFFFFF;font-weight:bold;") & "</th>"
    Next
    out = out & "</tr>"
    For i = 0 To rows.Count - 1
        Set r = rows(i)
        out = out & "<tr>"
        For j = 0 To UBound(keys)
            bg = "#DDEBF7"
            If green(j) Then bg = "#E2EFDA"
            v = r(keys(j))
            extra = "color:#000000;"
            If keys(j) = "location" Then extra = extra & "font-weight:bold;"
            out = out & "<td bgcolor=""" & bg & """ style=""" & CellStyle() & "background:" & bg & ";"">" & _
                Para(HtmlEscape(v), "0", True, extra) & "</td>"
        Next
        out = out & "</tr>"
    Next
    RenderTable = out & "</table>"
End Function

Private Function CellStyle() As String
    CellStyle = "border:1px solid #000000;padding:4px 10px;vertical-align:middle;"
End Function

' ´Ü¶ô ÇÏ³ª. Outlook ¸ÞÀÏ ÆíÁý±â(Word)¿¡ ³Ö¾îµµ ¸ð¾çÀÌ ¹Ù²îÁö ¾Êµµ·Ï Word ¹æ½ÄÀ¸·Î Àû´Â´Ù:
' ±ÛÀÚ´Â <p class="MsoNormal"><span> ¾È¿¡, ±Û²ÃÀº ÇÑ±Û¿ë(mso-fareast-font-family)±îÁö ÁöÁ¤, ÁÙ °£°Ý 1ÁÙ
' <o:p></o:p> ´Â ´Ü¶ô ±âÈ£¿¡µµ °°Àº ±ÛÀÚ Å©±â¸¦ ÁÖ´Â Word Ç¥±â (¾øÀ¸¸é ÁÙ ³ôÀÌ°¡ ¸ÞÀÏ ±âº» Å©±â·Î Ä¿Áü)
Private Function Para(ByVal content As String, ByVal margin As String, ByVal center As Boolean, ByVal extra As String) As String
    Dim out As String
    out = "<p class=""MsoNormal"""
    If center Then out = out & " align=""center"""
    out = out & " style=""margin:" & margin & ";line-height:normal;"
    If center Then out = out & "text-align:center;"
    out = out & """><span style=""font-size:10.0pt;font-family:" & FONT_CSS & ";mso-ascii-font-family:" & FONT_KO & _
        ";mso-fareast-font-family:" & FONT_KO & ";mso-hansi-font-family:" & FONT_KO & ";mso-bidi-font-family:" & FONT_KO & ";"
    Para = out & extra & """>" & content & "<o:p></o:p></span></p>"
End Function

Private Function HtmlEscape(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&#39;")
    HtmlEscape = s
End Function

Private Function FillTemplate(ByVal tpl As String, ByVal vars As Object) As String
    Dim k As Variant, out As String
    out = tpl
    For Each k In vars.Keys
        out = Replace(out, "{" & k & "}", CStr(vars(k)))
    Next
    out = RxReplace(out, "\{\w+\}", "")
    out = RxReplace(out, "[ \t]+", " ")
    FillTemplate = Trim(out)
End Function


'===============================================================================
' 8. °øÅë µµ±¸
'===============================================================================

Private Function CleanText(ByVal s As String) As String
    Dim lines As Variant, i As Long, ln As String, out As String
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, ChrW(&H200B), "")
    s = Replace(s, ChrW(&H200C), "")
    s = Replace(s, ChrW(&H200D), "")
    s = Replace(s, ChrW(&HFEFF), "")
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    lines = Split(s, vbLf)
    out = ""
    For i = 0 To UBound(lines)
        ln = Trim(RxReplace(CStr(lines(i)), "[ \t]+", " "))
        If ln <> "" Then
            If out <> "" Then out = out & vbLf
            out = out & ln
        End If
    Next
    CleanText = out
End Function

Private Function OneLine(ByVal s As String) As String
    OneLine = Replace(CleanText(s), vbLf, " ")
End Function

Private Function NewRegex(ByVal pattern As String, Optional ByVal ignoreCase As Boolean = True, Optional ByVal isGlobal As Boolean = False) As Object
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = pattern
    re.IgnoreCase = ignoreCase
    re.Global = isGlobal
    Set NewRegex = re
End Function

Private Function RxTest(ByVal pattern As String, ByVal s As String) As Boolean
    RxTest = NewRegex(pattern).Test(s)
End Function

Private Function RxReplace(ByVal s As String, ByVal pattern As String, ByVal repl As String) As String
    RxReplace = NewRegex(pattern, True, True).Replace(s, repl)
End Function

Private Function NewList() As Object
    Set NewList = CreateObject("Scripting.Dictionary")
End Function

Private Sub ListAdd(ByVal list As Object, ByVal v As Variant)
    list.Add list.Count, v
End Sub
