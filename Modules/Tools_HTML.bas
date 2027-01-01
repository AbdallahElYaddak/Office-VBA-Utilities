Attribute VB_Name = "Tools_HTML"
Option Explicit

'===============================================================================
' Module: Tools_HTML
' Library: VBA-Utilities
' Purpose: Pretty-print HTML, one block tag per line, indented by depth
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   ReadableHTML lays HTML out for reading. The line breaks in the input
'   and the spaces between tags are dropped; each block tag then starts a
'   new line, indented with one tab per nesting level. Inline tags (a, b,
'   i, strong, sup, sub and comments) stay in the text around them, with
'   or without attributes. The content of li and h1 to h4 stays on the
'   line of its opening tag; br gets a line of its own. Nothing is parsed
'   or validated: unclosed or mismatched tags only indent oddly.
'   Characters 1 and 2 (Chr(1), Chr(2)) stand in for an inline tag's
'   brackets while it works, so input holding them comes out changed.
'
' Usage:
'   Debug.Print ReadableHTML("<div><ul><li>A</li><li>B</li></ul></div>")
'   ' <div>
'   '     <ul>
'   '         <li>A</li>
'   '         <li>B</li>
'   '     </ul>
'   ' </div>
'
' Module Variables:
'   InlineTags        - tags kept in the text around them
'   InlineClosingTags - tags whose content stays on their own line
'   LineBreakTags     - tags that get a line of their own
'
' Dependencies:
'   None
'   - Host: Any
'
' Change Log:
'   v2.0 - 26-11-14
'       * Renamed from HTMLFormatter and taken into the library.
'       * ReadableHTML no longer changes the caller's variable (it came back
'         without its spaces, inline tags turned into "|b|" placeholders).
'       * Input starting with a closing tag, or holding a "<" with no ">"
'         after it, no longer raises error 5.
'       * A tag with attributes is treated like the bare tag: <a href=..>
'         and <i class=..> stay inline, <h2 class=..> keeps its content on
'         its line.
'       * IsInArray, Filler, CleanOf and treatInlineTags are Private
'         (Filler clashed with Tools_Strings.Filler); Sub test removed.
'   v1.0 - Original version (HTMLFormatter, set aside 26-09-27)
'   Full wording and older entries: ChangeLogs/Tools_HTML.txt (VBA-Utilities repo)
'===============================================================================

Private InlineTags As Variant
Private InlineClosingTags As Variant
Private LineBreakTags As Variant

'-------------------------------------------------------------------------------
' Function: ReadableHTML
' Purpose: Lay HTML out one block tag per line, indented by depth
'
' Parameters:
'   HTML - The HTML text; its line breaks are dropped
'
' Returns:
'   String - The laid-out HTML: lines end in Chr(10), indented with tabs
'
' Usage:
'   s = ReadableHTML("<div><p>Some <b>bold</b> text</p></div>")
'-------------------------------------------------------------------------------
Public Function ReadableHTML(ByVal HTML As String) As String
    Dim a As String, i As Long, l As Long
    Dim TabsNo As Long, MaxTabs As Long, TabsText As String
    Dim TagText As String, TagEnd As Long, PrevChar As String

    InlineTags = Array("!--", "a", "i", "b", "sup", "sub", "strong") 'kept in the text around them
    InlineClosingTags = Array("li", "h1", "h2", "h3", "h4") 'content stays on the opening tag's line
    LineBreakTags = Array("br", "br/", "br /") 'a line of their own

    a = CleanOf(HTML)
    TabsNo = -1
    i = 1
    l = Len(a)
    Do While i < l
        If Mid(a, i, 2) = "</" Then
            TagEnd = InStr(i + 2, a, ">")
            If TagEnd = 0 Then Exit Do
            TagText = TagName(Mid(a, i + 2, TagEnd - i - 2))
            If i > 1 Then PrevChar = Mid(a, i - 1, 1) Else PrevChar = ""
            If Not IsInArray(TagText, InlineClosingTags) Or PrevChar = ">" Then
                If i > 1 Then TabsText = Chr(10) & Filler(TabsNo, Chr(9)) Else TabsText = Filler(TabsNo, Chr(9))
                a = Left(a, i - 1) & TabsText & Right(a, Len(a) - i + 1)
                l = Len(a)
                i = i + Len(TabsText)
            End If
            TabsNo = TabsNo - 1
        Else
            Select Case Mid(a, i, 1)
            Case "<"
                TagEnd = InStr(i + 1, a, ">")
                If TagEnd = 0 Then Exit Do
                TagText = TagName(Mid(a, i + 1, TagEnd - i - 1))
                If Not IsInArray(TagText, InlineTags) Then
                    TabsNo = TabsNo + 1
                    If TabsNo > MaxTabs Then MaxTabs = TabsNo
                    If i > 1 Then TabsText = Chr(10) & Filler(TabsNo, Chr(9)) Else TabsText = Filler(TabsNo, Chr(9))
                    a = Left(a, i - 1) & TabsText & Right(a, Len(a) - i + 1)
                    l = Len(a)
                    i = i + Len(TabsText)
                    If IsInArray(TagText, LineBreakTags) Then TabsNo = TabsNo - 1
                End If
            Case ">"
                TagText = TagName(Mid(a, InStrRev(a, "<", i) + 1, i - InStrRev(a, "<", i) - 1))
                If Not IsInArray(TagText, InlineClosingTags) Then
                    TabsText = Chr(10) & Filler(TabsNo + 1, Chr(9))
                    a = Left(a, i) & TabsText & Right(a, Len(a) - i)
                End If
            Case Chr(10)
                If Mid(a, i + 1, 1) <> Chr(9) And Mid(a, i + 1, 1) <> "<" Then
                    TabsText = Chr(10) & Filler(TabsNo + 1, Chr(9))
                    a = Left(a, i) & TabsText & Right(a, Len(a) - i)
                    l = Len(a)
                    i = i + Len(TabsText)
                End If
            End Select
        End If
        i = i + 1
    Loop
    For TabsNo = MaxTabs To 0 Step -1
        a = Replace(a, Chr(10) & Filler(TabsNo, Chr(9)) & Chr(10), Chr(10))
    Next
    ReadableHTML = ShowInlineTags(a)
End Function

'-------------------------------------------------------------------------------
' Function: TagName
' Purpose: The name of a tag, from the text between its brackets
'
' Parameters:
'   TagText - What stands between "<" (or "</") and ">", attributes included
'
' Returns:
'   String - The name alone ("a" for 'a href="x"'), "!--" for a comment
'
' Usage:
'   TagName("h2 class=""t""") = "h2"
'-------------------------------------------------------------------------------
Private Function TagName(ByVal TagText As String) As String
    Dim p As Long
    If Left(TagText, 3) = "!--" Then
        TagName = "!--"
        Exit Function
    End If
    p = InStr(TagText, " ")
    If p > 0 Then TagName = Left(TagText, p - 1) Else TagName = TagText
End Function

'-------------------------------------------------------------------------------
' Function: HideInlineTags
' Purpose: Swap the brackets of every inline tag for Chr(1) and Chr(2)
'
' Description:
'   So that CleanOf and ReadableHTML see an inline tag, attributes and all,
'   as part of the text around it. ShowInlineTags puts the brackets back.
'
' Parameters:
'   Text - The HTML text
'
' Returns:
'   String - The text with the inline tags' brackets hidden
'
' Usage:
'   s = HideInlineTags(s)
'-------------------------------------------------------------------------------
Private Function HideInlineTags(ByVal Text As String) As String
    Dim i As Long, TagEnd As Long, NameStart As Long
    i = InStr(Text, "<")
    Do While i > 0
        TagEnd = InStr(i + 1, Text, ">")
        If TagEnd = 0 Then Exit Do
        NameStart = i + 1
        If Mid(Text, NameStart, 1) = "/" Then NameStart = NameStart + 1
        If IsInArray(TagName(Mid(Text, NameStart, TagEnd - NameStart)), InlineTags) Then
            Mid(Text, i, 1) = Chr(1)
            Mid(Text, TagEnd, 1) = Chr(2)
        End If
        i = InStr(i + 1, Text, "<")
    Loop
    HideInlineTags = Text
End Function

'-------------------------------------------------------------------------------
' Function: ShowInlineTags
' Purpose: Put back the brackets HideInlineTags hid
'
' Parameters:
'   Text - Text that went through HideInlineTags
'
' Returns:
'   String - The text with Chr(1) and Chr(2) turned back into "<" and ">"
'
' Usage:
'   s = ShowInlineTags(s)
'-------------------------------------------------------------------------------
Private Function ShowInlineTags(ByVal Text As String) As String
    ShowInlineTags = Replace(Replace(Text, Chr(1), "<"), Chr(2), ">")
End Function

'-------------------------------------------------------------------------------
' Function: IsInArray
' Purpose: Whether a string equals one of an array's items
'
' Parameters:
'   a   - The string to look for
'   Arr - A one-dimensional array of strings
'
' Returns:
'   Boolean - True when an item equals a (case-sensitive)
'
' Usage:
'   IsInArray("b", InlineTags) = True
'-------------------------------------------------------------------------------
Private Function IsInArray(ByVal a As String, ByVal Arr As Variant) As Boolean
    Dim i As Long
    For i = LBound(Arr) To UBound(Arr)
        IsInArray = a = Arr(i)
        If IsInArray Then Exit Function
    Next i
End Function

'-------------------------------------------------------------------------------
' Function: CleanOf
' Purpose: Drop the line breaks and the spaces between tags
'
' Parameters:
'   a - The HTML text
'
' Returns:
'   String - The text on one line, inline tags hidden (see HideInlineTags)
'
' Usage:
'   s = CleanOf(HTML)
'-------------------------------------------------------------------------------
Private Function CleanOf(ByVal a As String) As String
    Dim i As Long, l As Long
    a = Replace(a, Chr(13), "")
    a = Replace(a, Chr(10), "")
    a = HideInlineTags(a)
    For i = 1 To Len(a)
        Select Case Mid(a, i, 1)
        Case ">", "<"
            If i - l > 1 And l > 0 Then a = Left(a, l) & Right(a, Len(a) - i + 1)
            If i > 1 Then l = i
        Case Is <> " "
            l = 0
        End Select
    Next i
    CleanOf = a
End Function

'-------------------------------------------------------------------------------
' Function: Filler
' Purpose: A string of n copies of a text
'
' Parameters:
'   n        - Number of copies; 0 or less gives ""
'   FillChar - Text to repeat (default "0")
'
' Returns:
'   String - n copies of FillChar
'
' Usage:
'   Filler(2, Chr(9)) = Chr(9) & Chr(9)
'-------------------------------------------------------------------------------
Private Function Filler(ByVal n As Long, Optional ByVal FillChar As String = "0") As String
    If n > 0 Then Filler = Replace(Space$(n), " ", FillChar)
End Function
