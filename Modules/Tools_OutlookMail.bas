Attribute VB_Name = "Tools_OutlookMail"
Option Explicit

'=======================================================
' Module: Tools_OutlookMail
' Library: VBA-Utilities
' Purpose: Send Outlook mail and meeting invites from any Office host
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.1
' Platforms: Windows (Outlook COM automation; Scripting.FileSystemObject
'             and Scripting.Dictionary)
'
' Description:
'   SendEmailOutlook creates an Outlook MailItem - To, CC, BCC, subject,
'   plain or HTML body, comma-separated attachments, importance,
'   follow-up flag, deferred delivery - and sends or displays it. With
'   EmbedImages, the local pictures an HTML body links to travel inside
'   the mail (attached with a Content-ID), so recipients see them.
'   SendInviteToMultiple creates a meeting (AppointmentItem with
'   MeetingStatus olMeeting) and displays, sends or saves it.
'   Both attach to a running Outlook or start one, send from the account
'   whose address is eFrom (Outlook's default account without it), and
'   return False when they fail; the reason is logged (LogIt). When the
'   Outlook instance goes away before the item is sent (an Outlook
'   started by automation closes with its last window), they start a
'   new one and try again, twice at most, 3 seconds apart.
'   The code uses nothing of the host application, so it runs in Excel,
'   Word, Access and PowerPoint alike. An HTML body with pictures comes
'   from Tools_ToHtml (RangetoHTML takes an Excel range, a Word range or
'   a Word document); send it with EmbedImages, then call KillTemps
'   there. Outlook is late-bound: no reference needed.
'
' Usage:
'   sHtml = RangetoHTML(Sheet1.Range("A1:D20"))        ' Tools_ToHtml
'   ok = SendEmailOutlook("a@x.com", eSubject:="Report", eBody:=sHtml, HTMLmode:=True)
'   sHtml = RangetoHTML(ActiveDocument, ImagesToo:=True)
'   ok = SendEmailOutlook("a@x.com", "me@x.com", "Agenda", eBody:=sHtml, _
'                         HTMLmode:=True, EmbedImages:=True)
'   KillTemps                                  ' Tools_ToHtml, after sending
'   ok = SendEmailOutlook("a@x.com", eAttachment:="C:\a.pdf,C:\b.xlsx", eSend:=False)
'   ok = SendInviteToMultiple("a@x.com; b@x.com", Now + 1, 30, mSubject:="Review")
'
' Module Variables:
'   OutApp      - Public; the Outlook.Application in use, found or started
'                 on first need (GetOutlook)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any (Excel, Word, Access, PowerPoint)
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). To set it:
'                     Tools > <project> Properties > General >
'                     Conditional Compilation Arguments, add
'                     NO_TOOLS_LOG = 1 (several separated by " : "),
'                     then Debug > Compile and save. It is stored in
'                     the Office file: importing this module never
'                     sets it.
'
' Change Log:
'   v3.1 - 26-11-23
'       * The retry's wait sleeps 100 ms between DoEvents (it spun the CPU),
'         timed to a tenth of a second (it was whole seconds).
'   v3.0 - 26-11-22
'       * EmbedImages: the Content-ID was stored as garbage, so the
'         pictures did not show in the body; fixed.
'       * Renamed from Tools_Xl_OutlookMail; Host: Any - the retry waits
'         without Excel's Application.Wait.
'       * RangetoHTML, KillTemps and SetTempFolder moved to Tools_ToHtml,
'         whose default folder is %TEMP%\Tools_ToHtml.
'       * EmbedImages also removes every <link> tag naming a local file
'         (Word's themeData, colorSchemeMapping), not only File-List.
'   v2.0 - 26-11-21
'       * SendEmailOutlook and SendInviteToMultiple are Functions returning
'         True when done; a failure is logged and returns False. They
'         retry with a new Outlook when the instance went away.
'       * eFrom picks the account by its SMTP address (the match never
'         worked); no match fails instead of sending from another account;
'         without eFrom Outlook's default account sends (was the first).
'       * DeliveryTime is a Date (0 = at once), not text read by CDate.
'       * Enum members prefixed: omDisplay/omSend/omSave,
'         oiLow/oiNormal/oiHigh, obUnspecified/obPlain/obHTML; RichText
'         (which was HTML) is obHTML, and obRTF (3) is new.
'       * New EmbedImages option: local pictures in an HTML body are
'         attached with a Content-ID so recipients see them.
'       * RangetoHTML: ImagesToo now carries pictures and charts (it
'         carried none) and links them by full path; a unique file per
'         call (the same range twice raised 457); files in
'         %TEMP%\Tools_Xl_OutlookMail or SetTempFolder (new); returns ""
'         and logs on error, closing its temporary workbook.
'       * KillTemps deletes every kept file and its image folder, skips
'         missing ones and empties the list (it raised 53 and kept files).
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was SendEmailOutlookModule); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_OutlookMail.txt (VBA-Utilities repo)
'=======================================================

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private Const MODULE_NAME As String = "Tools_OutlookMail"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' MAPI property tags for embedded pictures
Private Const PR_ATTACH_CONTENT_ID As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
Private Const PR_ATTACHMENT_HIDDEN As String = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"

Public OutApp As Object
'-------------------------------------------------------
' Enum: olBodyMode
' Purpose: Body format for SendInviteToMultiple (written to .BodyFormat)
'
' Members:
'   obUnspecified - 0, olFormatUnspecified
'   obPlain       - 1, olFormatPlain
'   obHTML        - 2, olFormatHTML
'   obRTF         - 3, olFormatRichText
'-------------------------------------------------------
Public Enum olBodyMode
    obUnspecified = 0
    obPlain = 1
    obHTML = 2
    obRTF = 3
End Enum
'-------------------------------------------------------
' Enum: olSendMode
' Purpose: What SendInviteToMultiple does with the finished item
'
' Members:
'   omDisplay - 0, show it for the user to send
'   omSend    - 1, send it at once
'   omSave    - 2, save it to the calendar without sending
'-------------------------------------------------------
Public Enum olSendMode
    omDisplay = 0
    omSend = 1
    omSave = 2
End Enum
'-------------------------------------------------------
' Enum: olImportance
' Purpose: Item importance, numbered as Outlook's OlImportance
'
' Members:
'   oiLow    - 0, olImportanceLow
'   oiNormal - 1, olImportanceNormal
'   oiHigh   - 2, olImportanceHigh
'-------------------------------------------------------
Public Enum olImportance
    oiLow = 0
    oiNormal = 1
    oiHigh = 2
End Enum
'-------------------------------------------------------
' Function: SendInviteToMultiple
' Purpose: Create an Outlook meeting request and display, send or save it
'
' Parameters:
'   mrAtt       - Required attendees, "a@x.com; b@x.com"; required
'   mStart      - Start date and time; required
'   mDuration   - Length in minutes; default 15
'   moAtt       - Optional attendees; default none
'   mSubject    - Subject; default ""
'   mBody       - Body text; default ""
'   mBodyMode   - olBodyMode written to .BodyFormat; default obPlain
'   mLocation   - Location; default ""
'   mReminder   - Reminder, minutes before the start; default 15
'   eFrom       - SMTP address of the sending account; default Outlook's
'                 default account. An address no account has fails.
'   mImportance - olImportance; default oiNormal
'   mSend       - olSendMode; default omSave
'
' Returns:
'   Boolean - True when the item was displayed, sent or saved; False on
'             failure (logged)
'
' Usage:
'   ok = SendInviteToMultiple("a@x.com", Now + 1, 60, mSubject:="Kick-off", mSend:=omDisplay)
'-------------------------------------------------------
'@EntryPoint
Function SendInviteToMultiple(mrAtt As String, mStart As Date, Optional mDuration As Long = 15, _
    Optional moAtt As String, Optional mSubject As String, _
    Optional mBody As String, Optional mBodyMode As olBodyMode = obPlain, _
    Optional mLocation As String, Optional mReminder As Long = 15, _
    Optional eFrom As String, _
    Optional mImportance As olImportance = oiNormal, _
    Optional mSend As olSendMode = omSave) As Boolean
    Const PROC_NAME As String = "SendInviteToMultiple"
    Dim Outmeet As Object
    Dim Done As Boolean
    Dim Tries As Long

Start:
    On Error GoTo Fail
    Set Outmeet = GetOutlook().CreateItem(1)
    With Outmeet
        If Len(eFrom) Then Set .SendUsingAccount = GetAccount(eFrom)
        .MeetingStatus = 1
        .RequiredAttendees = mrAtt
        .OptionalAttendees = moAtt
        .Subject = mSubject
        .Start = mStart
        .Duration = mDuration
        .Importance = mImportance
        .BodyFormat = mBodyMode
        .Body = mBody
        .Location = mLocation
        .ReminderMinutesBeforeStart = mReminder
        Done = True
        Select Case mSend
            Case omDisplay: .Display
            Case omSend: .Send
            Case Else: .Save
        End Select
    End With
    SendInviteToMultiple = True
    Exit Function
Fail:
    If Not Done And Tries < 2 And IsDisconnect(Err.Number) Then
        Tries = Tries + 1
        LogIt LOG_WARNING, PROC_NAME, "Outlook went away (error " & Err.Number & "); trying again with a new instance"
        Set Outmeet = Nothing
        Set OutApp = Nothing
        Pause 3
        Resume Start
    End If
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    If Not Done Then DiscardItem Outmeet
End Function
'-------------------------------------------------------
' Function: SendEmailOutlook
' Purpose: Create an Outlook mail and send or display it
'
' Parameters:
'   eTo          - Recipients, "a@x.com; b@x.com"; required
'   eFrom        - SMTP address of the sending account; default Outlook's
'                  default account. An address no account has fails.
'   eSubject     - Subject; default ""
'   eAttachment  - Comma-separated full paths of files to attach;
'                  default none
'   eBody        - Body, plain text or HTML (see HTMLmode); default ""
'   HTMLmode     - True writes eBody to .HTMLBody, False to .Body;
'                  default False
'   Importance   - olImportance (oiLow, oiNormal, oiHigh); default oiNormal
'   FlagRequest  - Follow-up flag text, e.g. "Follow up"; default none
'   FlagDueBy    - Flag due date, used only with FlagRequest; default none
'   eCC          - CC recipients; default none
'   eBCC         - BCC recipients; default none
'   DeliveryTime - Deferred delivery date and time; default 0, at once
'   eSend        - True (default) sends; False displays the mail
'   EmbedImages  - With HTMLmode: True attaches every local picture the
'                  body links to (a full path or file:/// link, as
'                  RangetoHTML's ImagesToo writes) as a hidden attachment
'                  and points the link at it, so recipients see it;
'                  default False
'
' Returns:
'   Boolean - True when the mail was sent or displayed; False on failure
'             (logged)
'
' Usage:
'   ok = SendEmailOutlook("a@x.com", eSubject:="Hi", eBody:="<b>Hi</b>", HTMLmode:=True)
'   ok = SendEmailOutlook("a@x.com", DeliveryTime:=Date + 1 + TimeSerial(8, 0, 0))
'-------------------------------------------------------
'@EntryPoint
Function SendEmailOutlook(eTo As String, Optional eFrom As String, Optional eSubject As String, _
    Optional eAttachment As String, Optional eBody As String, _
    Optional HTMLmode As Boolean = False, Optional Importance As Long = oiNormal, _
    Optional FlagRequest As String = vbNullString, Optional FlagDueBy As Date, _
    Optional eCC As String, Optional eBCC As String, _
    Optional DeliveryTime As Date, Optional eSend As Boolean = True, _
    Optional EmbedImages As Boolean = False) As Boolean
    Const PROC_NAME As String = "SendEmailOutlook"
    Dim OutMail As Object
    Dim Splitter As Variant
    Dim i As Long
    Dim Done As Boolean
    Dim Tries As Long

Start:
    On Error GoTo Fail
    Set OutMail = GetOutlook().CreateItem(0)
    With OutMail
        If Len(eFrom) Then Set .SendUsingAccount = GetAccount(eFrom)
        .To = eTo
        .CC = eCC
        .BCC = eBCC
        .Subject = eSubject
        If DeliveryTime <> 0 Then .DeferredDeliveryTime = DeliveryTime
        If Len(FlagRequest) Then
            .FlagRequest = FlagRequest
            If FlagDueBy <> 0 Then .FlagDueBy = FlagDueBy
        End If
        .Importance = Importance
        Splitter = Split(eAttachment, ",")
        For i = LBound(Splitter) To UBound(Splitter)
            If Len(Trim$(Splitter(i))) Then .Attachments.Add Trim$(Splitter(i))
        Next
        If HTMLmode Then
            If EmbedImages Then
                .HTMLBody = EmbedLocalImages(OutMail, eBody)
            Else
                .HTMLBody = eBody
            End If
        Else
            .Body = eBody
        End If
        Done = True
        If eSend Then .Send Else .Display
    End With
    SendEmailOutlook = True
    Exit Function
Fail:
    If Not Done And Tries < 2 And IsDisconnect(Err.Number) Then
        Tries = Tries + 1
        LogIt LOG_WARNING, PROC_NAME, "Outlook went away (error " & Err.Number & "); trying again with a new instance"
        Set OutMail = Nothing
        Set OutApp = Nothing
        Pause 3
        Resume Start
    End If
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    If Not Done Then DiscardItem OutMail
End Function
'-------------------------------------------------------
' Function: GetOutlook
' Purpose: The Outlook.Application to use: OutApp if still alive, else a
'          running Outlook, else a new one
'
' Returns:
'   Object - Outlook.Application (also stored in OutApp)
'
' Usage:
'   Set OutMail = GetOutlook().CreateItem(0)
'-------------------------------------------------------
Private Function GetOutlook() As Object
    Dim Probe As String

    If Not OutApp Is Nothing Then
        On Error Resume Next
        Probe = OutApp.Name
        If Err.Number <> 0 Then Set OutApp = Nothing
        On Error GoTo 0
    End If
    If OutApp Is Nothing Then
        On Error Resume Next
        Set OutApp = GetObject(, "Outlook.Application")
        On Error GoTo 0
        If OutApp Is Nothing Then Set OutApp = CreateObject("Outlook.Application")
    End If
    Set GetOutlook = OutApp
End Function
'-------------------------------------------------------
' Function: GetAccount
' Purpose: The Outlook account whose SMTP address is EmailAddress
'
' Parameters:
'   EmailAddress - The account's address, any case; required
'
' Returns:
'   Object - The Account; raises error 5 when no account has the address
'
' Usage:
'   Set .SendUsingAccount = GetAccount("me@x.com")
'-------------------------------------------------------
Private Function GetAccount(ByVal EmailAddress As String) As Object
    Dim Acc As Object

    EmailAddress = LCase$(Trim$(EmailAddress))
    For Each Acc In GetOutlook().Session.Accounts
        If LCase$(Trim$(Acc.SmtpAddress)) = EmailAddress Then
            Set GetAccount = Acc
            Exit Function
        End If
    Next
    Err.Raise 5, MODULE_NAME & ".GetAccount", "No Outlook account has the address " & EmailAddress
End Function
'-------------------------------------------------------
' Function: EmbedLocalImages
' Purpose: Attach the local pictures an HTML body links to, and point the
'          links at the attachments
'
' Description:
'   Finds every src= value (quoted or not) that is a full local path or
'   a file:/// link to an existing file, attaches each file once as a
'   hidden attachment with a Content-ID, and replaces every link to it
'   with "cid:<id>". Links to the web, cid: and data: are left alone, as
'   is a path to a file that does not exist (logged as a warning).
'   Removes every <link> tag whose href is a local file (Excel's
'   File-List, Word's themeData and colorSchemeMapping).
'
' Parameters:
'   Mail - The MailItem to attach to; required
'   Html - The HTML body; required
'
' Returns:
'   String - The HTML with local links replaced by cid: links
'
' Usage:
'   .HTMLBody = EmbedLocalImages(OutMail, eBody)
'-------------------------------------------------------
Private Function EmbedLocalImages(ByVal Mail As Object, ByVal Html As String) As String
    Const PROC_NAME As String = "EmbedLocalImages"
    Dim FSO As Object
    Dim Done As Object
    Dim Att As Object
    Dim Pos As Long
    Dim ValStart As Long
    Dim ValEnd As Long
    Dim Quote As String
    Dim Link As String
    Dim FilePath As String
    Dim Cid As String

    ' <link> tags naming a local file - Excel's File-List, Word's themeData and
    ' colorSchemeMapping - are of no use in a mail and show the sender's path
    Pos = InStr(1, Html, "<link ", vbTextCompare)
    Do While Pos > 0
        ValEnd = InStr(Pos, Html, ">")
        If ValEnd = 0 Then Exit Do
        If IsLocalLinkTag(Mid$(Html, Pos, ValEnd - Pos + 1)) Then
            Html = Left$(Html, Pos - 1) & Mid$(Html, ValEnd + 1)
        Else
            Pos = ValEnd + 1
        End If
        Pos = InStr(Pos, Html, "<link ", vbTextCompare)
    Loop

    Set FSO = CreateObject("Scripting.FileSystemObject")
    Set Done = CreateObject("Scripting.Dictionary")
    Done.CompareMode = vbTextCompare
    Pos = InStr(1, Html, "src=", vbTextCompare)
    Do While Pos > 0
        ValStart = Pos + 4
        Quote = Mid$(Html, ValStart, 1)
        If Quote = """" Or Quote = "'" Then
            ValStart = ValStart + 1
            ValEnd = InStr(ValStart, Html, Quote)
        Else
            Quote = ""
            ValEnd = ValStart
            Do While ValEnd <= Len(Html)
                If InStr(" >" & vbTab & vbCr & vbLf, Mid$(Html, ValEnd, 1)) > 0 Then Exit Do
                ValEnd = ValEnd + 1
            Loop
        End If
        If ValEnd = 0 Then Exit Do
        Link = Mid$(Html, ValStart, ValEnd - ValStart)
        FilePath = LocalPathOf(Link)
        If Len(FilePath) Then
            If Not Done.Exists(Link) Then
                If FSO.FileExists(FilePath) Then
                    Cid = "img" & (Done.Count + 1) & "_" & Format$(Now, "hhnnss") & "@vbu"
                    Set Att = Mail.Attachments.Add(FilePath, 1, 0)
                    ' CStr: a String variable reaches late-bound SetProperty by
                    ' reference, and Outlook stores garbage (measured 26-11-22)
                    Att.PropertyAccessor.SetProperty PR_ATTACH_CONTENT_ID, CStr(Cid)
                    Att.PropertyAccessor.SetProperty PR_ATTACHMENT_HIDDEN, True
                    Done.Add Link, "cid:" & Cid
                Else
                    LogIt LOG_WARNING, PROC_NAME, "Picture not found, link left as it was: " & FilePath
                    Done.Add Link, Link
                End If
            End If
            Html = Left$(Html, ValStart - 1) & Done(Link) & Mid$(Html, ValEnd)
            ValEnd = ValStart + Len(Done(Link))
        End If
        Pos = InStr(ValEnd, Html, "src=", vbTextCompare)
    Loop
    EmbedLocalImages = Html
End Function
'-------------------------------------------------------
' Function: LocalPathOf
' Purpose: The Windows path a src= link names, or "" when it is not local
'
' Parameters:
'   Link - The src value
'
' Returns:
'   String - "C:\..." or "\\server\..." for a full path or file:/// link
'            (%20 decoded, "/" turned into "\"); "" otherwise
'
' Usage:
'   FilePath = LocalPathOf("file:///C:/Temp/a%20b.png")   ' C:\Temp\a b.png
'-------------------------------------------------------
Private Function LocalPathOf(ByVal Link As String) As String
    Dim p As String

    p = Trim$(Link)
    If LCase$(Left$(p, 8)) = "file:///" Then
        p = Mid$(p, 9)
    ElseIf LCase$(Left$(p, 7)) = "file://" Then
        p = "\\" & Mid$(p, 8)
    End If
    p = Replace(Replace(p, "/", "\"), "%20", " ")
    If p Like "[A-Za-z]:\*" Or Left$(p, 2) = "\\" Then LocalPathOf = p
End Function
'-------------------------------------------------------
' Function: IsLocalLinkTag
' Purpose: Whether a <link ...> tag's href names a local file
'
' Parameters:
'   Tag - The whole tag, "<link" to ">"
'
' Returns:
'   Boolean - True when the href value is a full local path, a file://
'             link, or a relative path (no scheme, as Word and Excel write
'             to their "_files" folder); False for http:, https:, cid:
'             and data: links and for a tag without href
'
' Usage:
'   If IsLocalLinkTag("<link rel=File-List href=""a_files/filelist.xml"">") Then
'-------------------------------------------------------
Private Function IsLocalLinkTag(ByVal Tag As String) As Boolean
    Dim Pos As Long
    Dim Href As String
    Dim Quote As String
    Dim ValEnd As Long

    Pos = InStr(1, Tag, "href=", vbTextCompare)
    If Pos = 0 Then Exit Function
    Href = Mid$(Tag, Pos + 5)
    Quote = Left$(Href, 1)
    If Quote = """" Or Quote = "'" Then
        ValEnd = InStr(2, Href, Quote)
        If ValEnd = 0 Then ValEnd = Len(Href) + 1
        Href = Mid$(Href, 2, ValEnd - 2)
    Else
        ValEnd = 1
        Do While ValEnd <= Len(Href)
            If InStr(" >" & vbTab & vbCr & vbLf, Mid$(Href, ValEnd, 1)) > 0 Then Exit Do
            ValEnd = ValEnd + 1
        Loop
        Href = Left$(Href, ValEnd - 1)
    End If
    Href = LCase$(Trim$(Href))
    If Len(Href) = 0 Then Exit Function
    If Left$(Href, 5) = "file:" Then
        IsLocalLinkTag = True
    ElseIf Href Like "[a-z]:\*" Or Href Like "[a-z]:/*" Or Left$(Href, 2) = "\\" Then
        IsLocalLinkTag = True
    Else
        ' no scheme (a ":" before any "/") means a relative path
        Pos = InStr(Href, ":")
        IsLocalLinkTag = (Pos = 0 Or (InStr(Href, "/") > 0 And InStr(Href, "/") < Pos))
    End If
End Function
'-------------------------------------------------------
' Sub: Pause
' Purpose: Wait some seconds in any host, letting the host process events
'
' Description:
'   Excel's Application.Wait does not exist in Word, Access or
'   PowerPoint. This sleeps 100 ms at a time (kernel32 Sleep), calling
'   DoEvents in between so the host keeps repainting, and times the
'   wait with Timer, which restarts at midnight.
'
' Parameters:
'   Seconds - How long to wait
'
' Usage:
'   Pause 3
'-------------------------------------------------------
Private Sub Pause(ByVal Seconds As Long)
    Dim StartTime As Double
    Dim Elapsed As Double

    StartTime = Timer
    Do
        DoEvents
        Sleep 100
        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + 86400#   ' past midnight
    Loop While Elapsed < Seconds
End Sub
'-------------------------------------------------------
' Function: IsDisconnect
' Purpose: Whether an error means the Outlook instance went away
'
' Description:
'   An Outlook started by automation shuts down when its last window
'   closes (measured 26-11-21: an item displayed and closed, then the
'   next call failed with 462 or 0x800706BE).
'
' Parameters:
'   ErrNumber - Err.Number
'
' Returns:
'   Boolean - True for 462, 0x800706BA, 0x800706BE and 0x80010108
'
' Usage:
'   If IsDisconnect(Err.Number) Then Set OutApp = Nothing
'-------------------------------------------------------
Private Function IsDisconnect(ByVal ErrNumber As Long) As Boolean
    Select Case ErrNumber
        Case 462, &H800706BA, &H800706BE, &H80010108
            IsDisconnect = True
    End Select
End Function
'-------------------------------------------------------
' Sub: DiscardItem
' Purpose: Close an unsent Outlook item without saving, ignoring errors
'
' Parameters:
'   Itm - The MailItem or AppointmentItem; Nothing does nothing
'
' Usage:
'   DiscardItem OutMail
'-------------------------------------------------------
Private Sub DiscardItem(ByVal Itm As Object)
    If Itm Is Nothing Then Exit Sub
    On Error Resume Next
    Itm.Close 1    'olDiscard
    On Error GoTo 0
End Sub
'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_WARNING or LOG_ERROR
'   ProcName - Procedure the line is about
'   Text     - Message
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, Err.Description
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Dim LevelName As String

    If Level = LOG_WARNING Then LevelName = "WARNING" Else LevelName = "ERROR"
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
