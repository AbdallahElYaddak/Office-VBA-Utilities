Attribute VB_Name = "Tools_Utilities"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Utilities
' Library: VBA-Utilities
' Purpose: Deprecated - split into Tools_Strings, Tools_Shell, Tools_API and others
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 4.0
' Platforms: Windows, Mac (no code left)
'
' Description:
'   Deprecated on 26-10-21 and emptied: its procedures moved, by subject,
'   to Tools_Strings (strings), Tools_Shell (shell), Tools_API
'   (IsGoodResponse), Tools_DateTime (ParseDate), Tools_Arrays (ToStr,
'   CollExists) and Tools_FileFolder (ReadFromText). Kept so that files
'   still carrying it update: manifest.json maps each procedure to its new
'   module, and Tools_Strings supersedes this one.
'
' Dependencies:
'   None
'
' Change Log:
'   v4.0 - 26-10-21
'       * Deprecated and emptied: split by subject. To Tools_Strings:
'         CleanName, CleanNameMode, ContainsWord, ClearFromStr, GetAcronym,
'         CleanURL, UnescapeLineBreaks. To Tools_Shell: ShellAndWait,
'         GetShellAndWait. To Tools_API: IsGoodResponse. To Tools_DateTime:
'         ParseDate. To Tools_Arrays: ToStr, CollExists. To Tools_FileFolder:
'         ReadFromText. An update replaces it with Tools_Strings and brings
'         in the others a file needs (manifest.json)
'   v3.6 - 26-10-20
'       * IsGoodResponse's Resp As Variant (any result). ClearFromStr's Chars
'         is Optional ByVal As String = " " (was an untyped Variant defaulted
'         by IsMissing); same results.
'   v3.5 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v3.4 - 26-10-15
'       * ParseDate accepts any separator in the date and time parts
'         ("10.5.2026" for "m/d/yyyy"), as Format writes the PC's own
'         (new private UnifySeparators)
'   v3.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v3.2 - 26-10-10
'       * ContainsWord: real whole-word test (any non-letter/digit/"_" is
'         a boundary; i tests only that occurrence; no Like wildcards).
'         New Optional AllowPlural; plurals now need AllowPlural:=True.
'       * Reserved words off identifiers: GetShellAndWait's local Output
'         is ShellOutput; parameter Name is SourceText in
'         RemoveWildCharacters and NameText in CleanName.
'       * IsGoodResponse: a number, Boolean, date or Null no longer raises
'         424 and logs an error; judged as EmptyIsOkay, same results.
'       * GetShellAndWait uses its own temp file per call, not the shared
'         %TEMP%\api_output.txt; file errors handled and logged.
'         ShellAndWait's unused TempFile removed.
'       * CollExists no longer raises on an object item (new private
'         ObjectEquals compares default values).
'       * ParseDate reads AM/PM after "hh:nn"; 12 AM is 00:00, 12 PM is
'         12:00 (was hour 24). CDate(0) documented as "could not parse".
'       * CleanName, SectionName mode: "a!@b" gives "ab" (was "a@b").
'       * ClearFromStr removes spaces only when Chars is omitted (it
'         always removed them).
'       * Docs: IsGoodResponse (one-element array is bad), ReadFromText
'         (missing file raises to the caller).
'       * RemoveWildCharacters renamed UnescapeLineBreaks (manifest.json
'         records it, so an update rewrites callers).
'   v3.1 - 26-10-08
'       * House documentation: banner rewritten, a block per procedure.
'       * Moved to Tools_Wd_Utilities: GetAsHTML, GetActiveFName,
'         GetTableByTitle, cellText, HyperlinkWord,
'         RemoveSpecificCommandButton. The module is now Host: Any.
'       * GetAcronym moved in from the project's Global_Functions.
'       * Tools_Log optional: WriteLog goes through a private LogIt, with
'         LOG_INFO / LOG_WARNING / LOG_ERROR replacing LogLevel names.
'       * Project constants now Private here: Separator, ASCII_* codes.
'       * Public Enum CompareType removed (owned by Tools_FileFolder).
'       * Public Enum xlNameMode renamed CleanNameMode; members unchanged.
'   v3.0 - Nov 2025 - Applied improvement #2
'       * Fixed All error handling patterns
'       * Improved logging throughout
'       * Added function documentation
'   v2.0 - Previous version
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_Utilities.txt (VBA-Utilities repo)
'=======================================================
