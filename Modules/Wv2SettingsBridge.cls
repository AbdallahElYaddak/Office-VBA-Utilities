VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2SettingsBridge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2SettingsBridge
' Library: VBA-Utilities
' Purpose: Search-engine settings for the settings page (a host object), saved to a file
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.2
' Platforms: Windows (x64 only, through Wv2Browser; settings file under %LOCALAPPDATA%)
'
' Description:
'   A narrow object the settings page's script calls directly.
'   Wv2Browser binds itself to one (BindBrowser) and attaches it to the
'   settings tab with AddHostObjectToScript under the name "Settings";
'   the page then calls, for example,
'   window.chrome.webview.hostObjects.sync.Settings.SetEngine("bing")
'   and gets the return value synchronously. Exposing this bridge
'   instead of Wv2Browser keeps tab operations (CloseTab, MoveTab) out
'   of the page's reach. The class's default Instancing (Private) is
'   enough for AddHostObjectToScript. Note that script can call every
'   Public member, the Load*, Debug_* and BindBrowser ones included.
'
'   Search engines are URL prefixes: the encoded search words are
'   appended. Presets: google, bing, duckduckgo (alias ddg), yahoo;
'   name <-> template conversion lives here only (ResolveTemplate,
'   TemplateToName, EngineList). Any other template is "custom": it
'   is accepted when, trimmed, it starts with http:// or https://, and
'   no stricter check is made, since a template such as
'   "https://example.com/search?q=" is an incomplete URL by design.
'
'   The choice persists in a key=value text file in the project's own
'   WebView2 folder (Tools_Wv2Loader.Wv2DataFolder):
'   %LOCALAPPDATA%\<project>\WebView2\Wv2Browser\settings.txt, so each
'   Office file keeps its own choice. It is written and read with VBA's
'   own file statements only (no Win32, no ADODB), so it works in any
'   host. A preset is saved as the single line engine=<name>; a custom
'   engine as engine=custom plus template=<URL>. A preset is saved by
'   name only so that a preset URL corrected in code is never
'   overridden by an old saved URL; switching from custom to a preset
'   therefore drops the saved custom URL. Save failures are ignored
'   (printed only). Wv2Browser.Class_Initialize reads the saved
'   engine through a temporary, unbound bridge (LoadEngineTemplate).
'
' Usage:
'   Set bridge = New Wv2SettingsBridge
'   bridge.BindBrowser browser
'   hr = pane.View_AddHostObjectToScript("Settings", bridge)
'   ' in the page: hostObjects.sync.Settings.SetEngine("ddg") -> "duckduckgo"
'   t = bridge.LoadEngineTemplate()        ' saved template, or ""
'
' Module Variables:
'   m_browser - the Wv2Browser the settings apply to; Nothing until
'               BindBrowser (Load* and the template preview work without)
'
' Dependencies:
'   - Wv2Browser: SearchEngine (Let), Debug_SearchEngine, Debug_NormalizeUrl
'   - Tools_Wv2Url: UrlEncodeComponent
'   - Tools_Wv2Loader: Wv2DataFolder
'   - Tools_Wv2Log: LogE, LogW
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2026 tarboh (WebView2-For-Excel-VBA)
'
'   Permission is hereby granted, free of charge, to any person obtaining a copy
'   of this software and associated documentation files (the "Software"), to deal
'   in the Software without restriction, including without limitation the rights
'   to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
'   copies of the Software, and to permit persons to whom the Software is
'   furnished to do so, subject to the following conditions:
'
'   The above copyright notice and this permission notice shall be included in all
'   copies or substantial portions of the Software.
'
'   THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
'   IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
'   FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
'   AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
'   LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
'   OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
'   SOFTWARE.
'
' Change Log:
'   v1.2 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.1 - 26-12-03
'       * Logging audit row 29: a settings file that could not be saved goes
'         to Tools_Wv2Log.LogE, an invalid custom search template to LogW;
'         both were Debug.Print only
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2SettingsBridge), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * The settings file moved from %APPDATA%\Wv2Browser to the
'         project's own folder, Wv2DataFolder()\Wv2Browser.
'   Full wording and older entries: ChangeLogs/Wv2SettingsBridge.txt (VBA-Utilities repo)
'=======================================================

Private Const SE_GOOGLE     As String = "https://www.google.com/search?q="
Private Const SE_BING       As String = "https://www.bing.com/search?q="
Private Const SE_DUCKDUCKGO As String = "https://duckduckgo.com/?q="
Private Const SE_YAHOO      As String = "https://search.yahoo.com/search?p="

Private Const STORE_SUBFOLDER As String = "Wv2Browser"
Private Const STORE_FILENAME  As String = "settings.txt"
Private Const STORE_KEY_ENGINE As String = "engine"
Private Const STORE_KEY_TEMPLATE As String = "template"

Private m_browser As Wv2Browser

'=======================================================
' Sub: BindBrowser
' Purpose: Bind the bridge to the Wv2Browser its settings apply to
'
' Description:
'   The reference runs one way, bridge -> browser. The browser hands
'   the bridge to the settings tab as a host object; when that tab
'   closes, WebView2 drops its reference and the bridge is released.
'
' Parameters:
'   br - the browser. Required.
'
' Usage:
'   m_settingsBridge.BindBrowser Me   ' in Wv2Browser
'=======================================================
Public Sub BindBrowser(ByVal br As Wv2Browser)
    Set m_browser = br
End Sub

'=======================================================
' Function: ResolveTemplate
' Purpose: Preset name -> search template
'
' Parameters:
'   engineName - google, bing, duckduckgo / ddg or yahoo; case and
'                surrounding spaces ignored. Required.
'
' Returns:
'   String - the template; "" for an unknown name
'
' Usage:
'   template = ResolveTemplate(engineName)
'=======================================================
Private Function ResolveTemplate(ByVal engineName As String) As String
    Dim key As String
    key = LCase$(Trim$(engineName))
    Select Case key
        Case "google":            ResolveTemplate = SE_GOOGLE
        Case "bing":              ResolveTemplate = SE_BING
        Case "duckduckgo", "ddg": ResolveTemplate = SE_DUCKDUCKGO
        Case "yahoo":             ResolveTemplate = SE_YAHOO
        Case Else:                ResolveTemplate = ""
    End Select
End Function

'=======================================================
' Function: TemplateToName
' Purpose: Search template -> preset name, or "custom"
'
' Parameters:
'   template - the template, compared exactly. Required.
'
' Returns:
'   String - google, bing, duckduckgo or yahoo; "custom" for anything
'            else
'
' Usage:
'   nm = TemplateToName(m_browser.Debug_SearchEngine())
'=======================================================
Private Function TemplateToName(ByVal template As String) As String
    Select Case template
        Case SE_GOOGLE:     TemplateToName = "google"
        Case SE_BING:       TemplateToName = "bing"
        Case SE_DUCKDUCKGO: TemplateToName = "duckduckgo"
        Case SE_YAHOO:      TemplateToName = "yahoo"
        Case Else:          TemplateToName = "custom"
    End Select
End Function

'=======================================================
' Function: GetEngine
' Purpose: The name of the browser's current search engine
'
' Description:
'   The settings page calls it on opening, to show the current choice.
'
' Returns:
'   String - the preset name, "custom", or "" when no browser is bound
'
' Usage:
'   ' script: hostObjects.sync.Settings.GetEngine()
'=======================================================
Public Function GetEngine() As String
    If m_browser Is Nothing Then
        GetEngine = ""
        Exit Function
    End If
    GetEngine = TemplateToName(m_browser.Debug_SearchEngine())
End Function

'=======================================================
' Function: SetEngine
' Purpose: Switch the browser to a preset engine and save the choice
'
' Description:
'   An unknown name falls back to Google. Sets Wv2Browser.SearchEngine
'   (whose Property Let guards against an empty template), then reads
'   back the engine actually set and saves it unless it is "custom".
'   Does nothing when no browser is bound.
'
' Parameters:
'   engineName - the preset name (see ResolveTemplate). Required.
'
' Returns:
'   String - the engine now set ("google" after an unknown name); ""
'            when no browser is bound
'
' Usage:
'   ' script: Settings.SetEngine("bing")
'   bridge.SetEngine "ddg"   ' from VBA: returns "duckduckgo"
'=======================================================
Public Function SetEngine(ByVal engineName As String) As String
    If m_browser Is Nothing Then
        Debug.Print "Wv2SettingsBridge.SetEngine: no browser bound, ignored (" & engineName & ")"
        SetEngine = ""
        Exit Function
    End If

    Dim template As String
    template = ResolveTemplate(engineName)

    If Len(template) = 0 Then
        Debug.Print "Wv2SettingsBridge.SetEngine: unknown engine name '" & engineName & _
                    "'; using the default (Google)."
        template = SE_GOOGLE
    End If

    m_browser.SearchEngine = template
    SetEngine = TemplateToName(m_browser.Debug_SearchEngine())
    Debug.Print "Wv2SettingsBridge.SetEngine: '" & engineName & "' -> '" & SetEngine & "'"

    If SetEngine <> "custom" And Len(SetEngine) > 0 Then
        SaveEngineName SetEngine
    End If
End Function

'=======================================================
' Function: NormalizeCustomTemplate
' Purpose: Validate a custom template: trimmed, non-empty, http(s)://
'
' Description:
'   Deliberately no stricter: a search template ends in an incomplete
'   query such as ?q=, which a general URL check would reject.
'
' Parameters:
'   template - the text to check. Required.
'
' Returns:
'   String - the trimmed template; "" when invalid
'
' Usage:
'   t = NormalizeCustomTemplate(template)
'=======================================================
Private Function NormalizeCustomTemplate(ByVal template As String) As String
    NormalizeCustomTemplate = ""

    Dim t As String
    t = Trim$(template)
    If Len(t) = 0 Then Exit Function

    Dim lo As String
    lo = LCase$(t)
    If Left$(lo, 7) = "http://" Or Left$(lo, 8) = "https://" Then
        NormalizeCustomTemplate = t
    End If
End Function

'=======================================================
' Function: SetCustomEngine
' Purpose: Apply and save a search template typed on the settings page
'
' Description:
'   Called by the page's Apply button for the custom field. A valid
'   template is set on the browser; when it equals a preset's URL it
'   is saved as that preset (name only), otherwise as engine=custom
'   plus the template. An invalid template, or no browser bound,
'   changes neither the browser nor the file.
'
' Parameters:
'   template - the URL prefix, e.g. https://example.com/search?q=.
'              Required.
'
' Returns:
'   String - "custom", the preset name the template matched, or ""
'            when invalid or no browser is bound
'
' Usage:
'   ' script: Settings.SetCustomEngine(input.value)
'=======================================================
Public Function SetCustomEngine(ByVal template As String) As String
    SetCustomEngine = ""

    If m_browser Is Nothing Then
        Debug.Print "Wv2SettingsBridge.SetCustomEngine: no browser bound, ignored"
        Exit Function
    End If

    Dim t As String
    t = NormalizeCustomTemplate(template)
    If Len(t) = 0 Then
        Tools_Wv2Log.LogW "Wv2SettingsBridge.SetCustomEngine: invalid template, ignored ('" & _
                    template & "')"
        Exit Function
    End If

    m_browser.SearchEngine = t

    Dim nm As String
    nm = TemplateToName(m_browser.Debug_SearchEngine())

    If nm = "custom" Then
        SaveSettingsFile "custom", t
    Else
        SaveSettingsFile nm, ""
        Debug.Print "Wv2SettingsBridge.SetCustomEngine: input matches a preset; saved as '" & _
                    nm & "'"
    End If

    SetCustomEngine = nm
    Debug.Print "Wv2SettingsBridge.SetCustomEngine: applied '" & t & "' -> '" & nm & "'"
End Function

'=======================================================
' Function: GetCustomTemplate
' Purpose: The starting value of the page's custom template field
'
' Description:
'   The browser's current template when it is a custom one; else the
'   custom template saved in the file (this works with no browser
'   bound); else "".
'
' Returns:
'   String - the custom template, or ""
'
' Usage:
'   ' script: input.value = Settings.GetCustomTemplate()
'=======================================================
Public Function GetCustomTemplate() As String
    Dim t As String
    t = ""

    If Not m_browser Is Nothing Then
        Dim cur As String
        cur = m_browser.Debug_SearchEngine()
        If TemplateToName(cur) = "custom" Then t = cur
    End If

    If Len(t) = 0 Then t = LoadCustomTemplate()

    GetCustomTemplate = t
End Function

'=======================================================
' Function: PreviewUrl
' Purpose: The URL the browser would go to for this text, with the current engine
'
' Description:
'   Goes through Wv2Browser's own address-bar normalisation
'   (Debug_NormalizeUrl), so the result is what a real search does;
'   text that already looks like a URL comes back as that URL.
'
' Parameters:
'   terms - the text typed. Required.
'
' Returns:
'   String - the URL; "" when no browser is bound
'
' Usage:
'   ' script: preview.textContent = Settings.PreviewUrl("hello world")
'=======================================================
Public Function PreviewUrl(ByVal terms As String) As String
    If m_browser Is Nothing Then
        PreviewUrl = ""
        Exit Function
    End If
    PreviewUrl = m_browser.Debug_NormalizeUrl(terms)
End Function

'=======================================================
' Function: PreviewUrlFor
' Purpose: The search URL a given preset would build, without switching to it
'
' Description:
'   Template plus Tools_Wv2Url.UrlEncodeComponent(terms), the same
'   encoding a real search uses. An unknown name previews Google.
'   Returns "" when no browser is bound, although it does not use it.
'
' Parameters:
'   engineName - the preset name. Required.
'   terms      - the search words. Required.
'
' Returns:
'   String - the URL; "" when no browser is bound
'
' Usage:
'   ' script: Settings.PreviewUrlFor("bing", "hello")
'=======================================================
Public Function PreviewUrlFor(ByVal engineName As String, ByVal terms As String) As String
    If m_browser Is Nothing Then
        PreviewUrlFor = ""
        Exit Function
    End If

    Dim template As String
    template = ResolveTemplate(engineName)
    If Len(template) = 0 Then template = SE_GOOGLE

    PreviewUrlFor = template & Tools_Wv2Url.UrlEncodeComponent(terms)
End Function

'=======================================================
' Function: PreviewUrlForTemplate
' Purpose: The search URL a not-yet-applied custom template would build
'
' Description:
'   For the live preview while the user types; changes nothing. The
'   encoding is done here in VBA rather than in the page, so the
'   preview matches the real search exactly. Needs no browser.
'
' Parameters:
'   template - the template being typed. Required.
'   terms    - the search words. Required.
'
' Returns:
'   String - the URL; "" when the template is invalid (the page shows
'            an error)
'
' Usage:
'   ' script: Settings.PreviewUrlForTemplate(input.value, "hello")
'=======================================================
Public Function PreviewUrlForTemplate(ByVal template As String, ByVal terms As String) As String
    PreviewUrlForTemplate = ""

    Dim t As String
    t = NormalizeCustomTemplate(template)
    If Len(t) = 0 Then Exit Function

    PreviewUrlForTemplate = t & Tools_Wv2Url.UrlEncodeComponent(terms)
End Function

'=======================================================
' Function: EngineList
' Purpose: The preset engines as a JSON array, for the page to draw its cards
'
' Description:
'   Each item is {"id", "label", "template"}. Built by plain
'   concatenation: the values are fixed ASCII and need no escaping. A
'   new preset is added here and in ResolveTemplate and TemplateToName.
'
' Returns:
'   String - the JSON array
'
' Usage:
'   ' script: JSON.parse(Settings.EngineList())
'=======================================================
Public Function EngineList() As String
    Dim s As String
    s = "["
    s = s & "{""id"":""google"",""label"":""Google"",""template"":""" & SE_GOOGLE & """},"
    s = s & "{""id"":""bing"",""label"":""Bing"",""template"":""" & SE_BING & """},"
    s = s & "{""id"":""duckduckgo"",""label"":""DuckDuckGo"",""template"":""" & SE_DUCKDUCKGO & """},"
    s = s & "{""id"":""yahoo"",""label"":""Yahoo"",""template"":""" & SE_YAHOO & """}"
    s = s & "]"
    EngineList = s
End Function

'=======================================================
' Function: SettingsPath
' Purpose: Full path of the settings file
'
' Returns:
'   String - Wv2DataFolder()\Wv2Browser\settings.txt, that is
'            %LOCALAPPDATA%\<project>\WebView2\Wv2Browser\settings.txt;
'            "" when that folder is not available, which skips
'            loading and saving
'
' Usage:
'   path = SettingsPath()
'=======================================================
Private Function SettingsPath() As String
    Dim base As String
    base = Wv2DataFolder()
    If Len(base) = 0 Then
        SettingsPath = ""
        Exit Function
    End If
    SettingsPath = base & "\" & STORE_SUBFOLDER & "\" & STORE_FILENAME
End Function

'=======================================================
' Sub: EnsureFolder
' Purpose: Create Wv2DataFolder()\Wv2Browser when it is missing
'
' Description:
'   Errors are ignored here (On Error Resume Next); the save that
'   follows fails and is ignored in turn.
'
' Usage:
'   EnsureFolder
'=======================================================
Private Sub EnsureFolder()
    Dim base As String
    base = Wv2DataFolder()
    If Len(base) = 0 Then Exit Sub

    Dim folder As String
    folder = base & "\" & STORE_SUBFOLDER

    On Error Resume Next
    If Len(Dir$(folder, vbDirectory)) = 0 Then
        MkDir folder
    End If
    On Error GoTo 0
End Sub

'=======================================================
' Function: LoadEngineName
' Purpose: The saved engine name, unchecked
'
' Returns:
'   String - the engine= value (a preset name or "custom"); "" when
'            there is no file, no key or a read error
'
' Usage:
'   Debug.Print bridge.LoadEngineName()
'=======================================================
Public Function LoadEngineName() As String
    LoadEngineName = LoadValue(STORE_KEY_ENGINE)
End Function

'=======================================================
' Function: LoadCustomTemplate
' Purpose: The saved custom template, validated
'
' Returns:
'   String - the template= value when it passes
'            NormalizeCustomTemplate; "" otherwise
'
' Usage:
'   t = bridge.LoadCustomTemplate()
'=======================================================
Public Function LoadCustomTemplate() As String
    LoadCustomTemplate = NormalizeCustomTemplate(LoadValue(STORE_KEY_TEMPLATE))
End Function

'=======================================================
' Function: LoadValue
' Purpose: Read one key from the settings file
'
' Description:
'   Reads every <key>=<value> line; only the first "=" separates, so a
'   value may contain "=" (template=https://x/search?q=). Keys are
'   compared case-insensitively, key and value are trimmed, unknown
'   keys are skipped, and the last line for a key wins.
'
' Parameters:
'   keyName - the key, e.g. "engine". Required.
'
' Returns:
'   String - the value; "" when there is no file, no key or a read
'            error
'
' Usage:
'   v = LoadValue(STORE_KEY_ENGINE)
'=======================================================
Private Function LoadValue(ByVal keyName As String) As String
    LoadValue = ""

    Dim path As String
    path = SettingsPath()
    If Len(path) = 0 Then Exit Function

    On Error GoTo done
    If Len(Dir$(path)) = 0 Then Exit Function   ' no file

    Dim fno As Integer
    fno = FreeFile
    Open path For Input As #fno

    Dim ln As String, eqPos As Long, k As String, v As String
    Do Until EOF(fno)
        Line Input #fno, ln
        eqPos = InStr(ln, "=")
        If eqPos > 0 Then
            k = LCase$(Trim$(Left$(ln, eqPos - 1)))
            v = Trim$(Mid$(ln, eqPos + 1))
            If k = LCase$(keyName) Then
                LoadValue = v   ' no Exit Do: the last line for the key wins
            End If
        End If
    Loop

    Close #fno
    Exit Function

done:
    On Error Resume Next
    Close #fno
    On Error GoTo 0
    LoadValue = ""
End Function

'=======================================================
' Function: LoadEngineTemplate
' Purpose: The saved engine as a search template, for Wv2Browser at start-up
'
' Description:
'   A saved preset name resolves to its template; engine=custom gives
'   the validated template= line. Nothing saved, an unknown name or a
'   broken template gives "", and the browser keeps its default
'   (Google). The browser thus gets a template or nothing, and never
'   needs to know engine names. Needs no browser bound.
'
' Returns:
'   String - the template; "" when there is none usable
'
' Usage:
'   savedTemplate = initBridge.LoadEngineTemplate()   ' Wv2Browser
'=======================================================
Public Function LoadEngineTemplate() As String
    Dim name As String
    name = LoadEngineName()
    If Len(name) = 0 Then
        LoadEngineTemplate = ""
        Exit Function
    End If

    If LCase$(Trim$(name)) = "custom" Then
        LoadEngineTemplate = LoadCustomTemplate()
        Exit Function
    End If

    LoadEngineTemplate = ResolveTemplate(name)   ' "" for an unknown name
End Function

'=======================================================
' Sub: SaveEngineName
' Purpose: Save a preset engine name (the file becomes the one line engine=<name>)
'
' Parameters:
'   engineName - the name to save. Required.
'
' Usage:
'   SaveEngineName SetEngine   ' in SetEngine
'=======================================================
Private Sub SaveEngineName(ByVal engineName As String)
    SaveSettingsFile engineName, ""
End Sub

'=======================================================
' Sub: SaveSettingsFile
' Purpose: Rewrite the settings file: engine=, and template= when given
'
' Description:
'   Creates the folder when missing and overwrites the whole file.
'   Called with template "" for a preset, so the template line goes.
'   Does nothing when the data folder is not available; a write error is printed to
'   the Immediate window and otherwise ignored.
'
' Parameters:
'   engineName - the engine= value. Required.
'   template   - the template= value; "" writes no template line.
'                Required.
'
' Usage:
'   SaveSettingsFile "custom", t
'=======================================================
Private Sub SaveSettingsFile(ByVal engineName As String, ByVal template As String)
    Dim path As String
    path = SettingsPath()
    If Len(path) = 0 Then Exit Sub

    EnsureFolder

    On Error GoTo fail
    Dim fno As Integer
    fno = FreeFile
    Open path For Output As #fno
    Print #fno, STORE_KEY_ENGINE & "=" & engineName
    If Len(template) > 0 Then
        Print #fno, STORE_KEY_TEMPLATE & "=" & template
    End If
    Close #fno
    Debug.Print "Wv2SettingsBridge.SaveSettingsFile: saved '" & engineName & "'" & _
                IIf(Len(template) > 0, " / template=" & template, "") & " -> " & path
    Exit Sub

fail:
    On Error Resume Next
    Close #fno
    On Error GoTo 0
    Tools_Wv2Log.LogE "Wv2SettingsBridge.SaveSettingsFile: save failed (ignored) '" & engineName & "'"
End Sub

'=======================================================
' Sub: Debug_SaveEngineName
' Purpose: Test hook: Public wrapper of SaveEngineName
'
' Description:
'   For tests of the save / load round trip; the normal code paths do
'   not use it.
'
' Parameters:
'   engineName - the name to save. Required.
'
' Usage:
'   bridge.Debug_SaveEngineName "bing"
'=======================================================
Public Sub Debug_SaveEngineName(ByVal engineName As String)
    SaveEngineName engineName
End Sub

'=======================================================
' Sub: Debug_SaveSettings
' Purpose: Test hook: Public wrapper of SaveSettingsFile
'
' Description:
'   Lets tests save the engine and template as a pair and restore them
'   afterwards; the normal code paths do not use it. Writes the values
'   unchecked.
'
' Parameters:
'   engineName - the engine= value. Required.
'   template   - the template= value; "" for none. Required.
'
' Usage:
'   bridge.Debug_SaveSettings oldEngine, oldTemplate
'=======================================================
Public Sub Debug_SaveSettings(ByVal engineName As String, ByVal template As String)
    SaveSettingsFile engineName, template
End Sub
