Attribute VB_Name = "Tools_RegexEngine"
Option Explicit

'=======================================================
' Module: Tools_RegexEngine
' Library: VBA-Utilities
' Purpose: A regular-expression engine in plain VBA, for when VBScript.RegExp is not there
' Author: sihlfall and contributors, vba-regex (https://github.com/sihlfall/vba-regex) -
'         the engine, commit afe99fd (dev 84d5142 + sihlfall/vba-regex#22)
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         the single-module build and the string-level API
' License: MIT (vba-regex, Copyright (c) 2023 sihlfall); the notice is below, before the Change Log
' Version: 1.0
' Platforms: Windows, Mac (untested; plain VBA, no Declare and no COM object)
'
' Description:
'   vba-regex's 18 modules built into one by scripts/regex_engine/build_regex_engine.py
'   (VBA-Utilities repo). Do not edit the engine part by hand: change the build or the
'   engine and build again. The engine follows JavaScript regular expressions; the
'   string-level API at the top (RegexEngine*) gives the results VBScript.RegExp gives,
'   for Tools_Regex to use when it cannot create a RegExp. Every engine procedure is
'   Private except its own API. About 100 times slower than RegExp.
'
' Usage:
'   If RegexEngineTest("\d+", "abc 123") Then ...
'   s = RegexEngineReplace("(\d{3})[\s.-](\d{4})", "Call 555.1234", "$1-$2")
'   m = RegexEngineExecute("\d+", "a1 b22")   ' array of matches, see the procedure
'   ' The engine's own API:
'   Dim Rx As RegexTy
'   InitializeRegex Rx, "(?<y>\d{4})"
'   Debug.Print MatchReplace(Rx, "[$<y>]", "in 1776")   ' "in [1776]"
'
' Dependencies:
'   - Host: Any
'
' vba-regex licence:
'   MIT License
'
'   Copyright (c) 2023 sihlfall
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
'   v1.0 - 26-12-02
'       * Original version: vba-regex built into one module, with a string-level API (RegexEngine*) giving VBScript.RegExp's results
'       * Engine changes: VBScript's case folding; captures of repeated groups that can match empty taken as VBScript does
'       * A runaway search raises error 7, as RegExp does
'   Full wording and older entries: ChangeLogs/Tools_RegexEngine.txt (VBA-Utilities repo)
'=======================================================

' The string-level API of Tools_RegexEngine. build_regex_engine.py puts the
' declarations above the engine's and the procedures after them; this file is
' not a module of its own.

Private Const MODULE_NAME As String = "Tools_RegexEngine"

' VBScript.RegExp's errors, raised for a pattern it rejects
Private Const VBS_SYNTAX As Long = 5017       ' Syntax error in regular expression
Private Const VBS_QUANTIFIER As Long = 5018   ' Unexpected quantifier
Private Const VBS_BRACKET As Long = 5019      ' Expected ']' in regular expression
Private Const VBS_PAREN As Long = 5020        ' Expected ')' in regular expression
Private Const VBS_RANGE As Long = 5021        ' Invalid range in character set
Private Const VBS_OUT_OF_MEMORY As Long = 7   ' what RegExp raises when its backtracking runs away

' VBScript's \s, written for the inside of an engine class
Private Const VBS_SPACES As String = "\t\n\v\f\r "

' What the last token of the pattern was (VbsToEngine)
Private Const PREV_NONE As Long = 0           ' nothing to repeat: start, (, |, ^, $, \b
Private Const PREV_ATOM As Long = 1           ' something a quantifier may follow
Private Const PREV_QUANT As Long = 2          ' a quantifier; only ? (lazy) may follow
Private Const PREV_LAZY As Long = 3           ' a lazy quantifier; nothing may follow

' ==== vba-regex engine (commit afe99fd (dev 84d5142 + sihlfall/vba-regex#22)) ====

' ---- StaticStringBuilder ----
'
' StaticStringBuilder
' v0.1.1 by Sihlfall
' MIT license
'
' A (relatively) performant, portable StringBuilder user-defined type for VBA / VB6.
'
' Usage:
' Copy this module into your project.
'
' Dim sb As StaticStringBuilder.Ty
' StaticStringBuilder.AppendStr sb, "First"
' StaticStringBuilder.AppendStr sb, "Second"
' StaticStringBuilder.AppendStr sb, "Third"
'
' Dim s As String
' s = StaticStringBuilder.GetStr(sb)
' ' Now s equals "FirstSecondThird"
'

Private Enum StaticStringBuilderConstant
    ' Must be at least 2.
    STATIC_STRING_BUILDER_DEFAULT_MINIMUM_CAPACITY = 16
End Enum

' The StaticStringBuilder type.
' Best do not access its fields directly, but rather use the below subroutines.
Private Type StaticStringBuilder
    Active As Integer            ' index of the currently active buffer (0 or 1)
    Buffer(0 To 1) As String     ' .buffer(.active) is the currently active buffer
    Capacity As Long             ' current allocated capacity in characters
    Length As Long               ' current length of the string, in characters
    MinimumCapacity As Long      ' minimum capacity set (0 or >= 2)
End Type

''' subroutines and functions

' ---- ArrayBuffer ----
Private Type ArrayBuffer
    Buffer() As Long
    Capacity As Long
    Length As Long
End Type

Private Enum ArrayBufferConstant
    ARRAY_BUFFER_MINIMUM_CAPACITY = 16
End Enum

' ---- RegexNumericConstants ----

Private Enum NumericConstantLong
    LONG_FIRST_BIT = &H80000000
    LONG_ALL_BUT_FIRST_BIT = Not LONG_FIRST_BIT
    LONG_MIN = &H80000000
    LONG_MAX = &H7FFFFFFF
    LONG_MAX_DIV_10 = LONG_MAX \ 10
End Enum

' ---- RegexErrors ----

Private Enum RegexErrType
    REGEX_ERR = vbObjectError + 3000

    REGEX_ERR_INVALID_REGEXP_ESCAPE = REGEX_ERR + 1
    REGEX_ERR_INVALID_ESCAPE = REGEX_ERR + 2
    REGEX_ERR_INVALID_RANGE = REGEX_ERR + 3
    REGEX_ERR_UNTERMINATED_CHARCLASS = REGEX_ERR + 4
    REGEX_ERR_INVALID_REGEXP_GROUP = REGEX_ERR + 6
    REGEX_ERR_INVALID_REGEXP_CHARACTER = REGEX_ERR + 7
    REGEX_ERR_INVALID_QUANTIFIER = REGEX_ERR + 8
    REGEX_ERR_UNEXPECTED_END_OF_PATTERN = REGEX_ERR + 9
    REGEX_ERR_UNEXPECTED_REGEXP_TOKEN = REGEX_ERR + 10
    REGEX_ERR_UNEXPECTED_CLOSING_PAREN = REGEX_ERR + 11
    REGEX_ERR_INVALID_QUANTIFIER_NO_ATOM = REGEX_ERR + 12
    REGEX_ERR_INVALID_IDENTIFIER = REGEX_ERR + 13
    REGEX_ERR_INVALID_MODIFIER = REGEX_ERR + 14

    REGEX_ERR_INTERNAL_LOGIC_ERR = REGEX_ERR + 20
    REGEX_ERR_UNSUPPORTED = REGEX_ERR + 21

    REGEX_ERR_INVALID_FLAG_ERR = REGEX_ERR + 30
    REGEX_ERR_INVALID_REPLACEMENT_STRING = REGEX_ERR + 31

    REGEX_ERR_INVALID_INPUT = REGEX_ERR + 50
    REGEX_ERR_STEP_LIMIT = REGEX_ERR + 51
End Enum

' ---- RegexBytecode ----

Private Enum BytecodeDescriptionConstant
    BYTECODE_IDX_MAX_PROPER_CAPTURE_SLOT = 0
    BYTECODE_IDX_N_IDENTIFIERS = 1
    BYTECODE_IDX_PROPERTIES = 2
    BYTECODE_IDX_START_WITH_PREFIX = 3
    BYTECODE_IDX_START_ACTUAL = 4
    BYTECODE_IDX_START_AFTER_CAPTURES = 5 ' first forward instruction after leading SAVE / SET_NAMED
    BYTECODE_IDX_START_DFA_BW_RUN = 6
    BYTECODE_IDX_REOP_PERFORM_ASSERT = 7
    BYTECODE_IDX_REOP_MATCH_PREV = 8
    BYTECODE_IDX_REOP_MATCH_OLD = 9
    BYTECODE_FIXED_PROLOGUE_LAST_IDX = 9
    BYTECODE_IDENTIFIER_MAP_BEGIN = 10
    BYTECODE_IDENTIFIER_MAP_ENTRY_SIZE = 3
    BYTECODE_IDENTIFIER_MAP_ENTRY_START_IN_PATTERN = 0
    BYTECODE_IDENTIFIER_MAP_ENTRY_LENGTH_IN_PATTERN = 1
    BYTECODE_IDENTIFIER_MAP_ENTRY_ID = 2

    BYTECODE_PROPERTY_CASE_INSENSITIVE = 1
    BYTECODE_PROPERTY_REQUIRES_DFS_MATCHING = 2
    BYTECODE_PROPERTY_PREFER_DFS = 4 ' single path after a mandatory start anchor

    ' Todo: Introduce special value or restrict max. explicit quantifier value to RegexNumericConstants.LONG_MAX - 1
    RE_QUANTIFIER_INFINITE = &H7FFFFFFF
End Enum

Private Enum ModifierMaskConstant
    MODIFIER_I_WRITE = &H100&
    MODIFIER_I_ACTIVE = &H200&
    MODIFIER_I_MASK = MODIFIER_I_ACTIVE Or MODIFIER_I_WRITE
    MODIFIER_M_WRITE = &H400&
    MODIFIER_M_ACTIVE = &H800&
    MODIFIER_M_MASK = MODIFIER_M_ACTIVE Or MODIFIER_M_WRITE
    MODIFIER_S_WRITE = &H1000&
    MODIFIER_S_ACTIVE = &H2000&
    MODIFIER_S_MASK = MODIFIER_S_ACTIVE Or MODIFIER_S_WRITE

    ' ! We guarantee that MODIFIER_WRITE_MASK * 2 = MODIFIER_ACTIVE_MASK.
    ' Our code relies on this.
    MODIFIER_WRITE_MASK = &H15555555
    MODIFIER_ACTIVE_MASK = &H2AAAAAAA
End Enum

' regexp opcodes
Private Enum ReOpType
    REOP_OPCODE_MASK = &HFF&
    REOP_FLAGS_MASK = &HF00&

    REOP_FLAG_POSSESSIVE = &H100&

    ' There are places in the code where the numerical values of these constants are
    ' significant. If you make changes, please search for __REOP_NUMERICAL_VALUES__
    ' to find them.
    REOP_INVALID_OPCODE = 0
    REOP_MATCH = 1
    REOP_CHAR = 2
    REOP_DOT = 3
    REOP_RANGES = 4 ' nranges [must be >= 1], chfrom, chto, chfrom, chto, ...
    REOP_INVRANGES = 5
    REOP_JUMP = 6
    REOP_SPLIT1 = 7 ' prefer direct
    REOP_SPLIT2 = 8 ' prefer jump
    REOP_SAVE = 9
    REOP_SET_NAMED = 10 ' id, capture num
    REOP_LOOKPOS = 11
    REOP_LOOKNEG = 12
    REOP_BACKREFERENCE = 13
    REOP_ASSERT_START = 14
    REOP_ASSERT_END = 15
    REOP_ASSERT_WORD_BOUNDARY = 16
    REOP_ASSERT_NOT_WORD_BOUNDARY = 17
    REOP_REPEAT_EXACTLY_INIT = 18 ' <none>
    REOP_REPEAT_EXACTLY_START = 19 ' quantity [must be >= 1], offset
    REOP_REPEAT_EXACTLY_END = 20 ' quantity [must be >= 1], offset
    REOP_REPEAT_MAX_HUMBLE_INIT = 21 ' <none>
    REOP_REPEAT_MAX_HUMBLE_START = 22 ' quantity, offset
    REOP_REPEAT_MAX_HUMBLE_END = 23 ' quantitiy, offset
    REOP_REPEAT_MAX_GREEDY_INIT = 24 ' <none>
    REOP_REPEAT_MAX_GREEDY_START = 25 ' quantity, offset
    REOP_REPEAT_MAX_GREEDY_END = 26 ' quantitiy, offset
    REOP_CHECK_LOOKAHEAD = 27 ' <none>
    REOP_CHECK_LOOKBEHIND = 28 ' <none>
    REOP_END_LOOKPOS = 29 ' <none>
    REOP_END_LOOKNEG = 30 ' <none>
    REOP_COMMIT_POSSESSIVE = 31 ' <none>
    REOP_FAIL = 32
    REOP_STRING = 33

    REOP_PERFORM_ASSERT = 34 ' <none>, used internally by DFA matcher
    REOP_MATCH_PREV = 35
    REOP_MATCH_OLD = 36
    ' Post-body splits: relative body target, with the continuation immediately
    ' after the operand. These keep initial entry distinct from another iteration.
    REOP_LOOP_GREEDY = 37 ' prefer body
    REOP_LOOP_HUMBLE = 38 ' prefer continuation
    REOP_LOOP_INIT = 39 ' entry marker for +; no operands, not a repeat target
End Enum

' ---- RegexAst ----
' Tools_RegexEngine: set by PrepareStackAndBytecodeBuffer when a star or plus
' repeats a body that can match empty; MatchNext then takes captures with DFS.
Private Const BYTECODE_PROPERTY_CAPTURES_BY_DFS As Long = 8
Private NullableLoopSeen As Boolean

Private Enum AstNodeType
    ' We guarantee: All AST_ constants are >= 0.
    ' ! The parser relies on AST_ASSERT_LOOKAHEAD and LOOKBEHIND being >= 0.
    '
    ' There are places in the code where the numerical values of these constants are
    ' significant. If you make changes, please search for __AST_NUMERICAL_VALUES__
    ' to find them.
    MIN_AST_CODE = 0
    AST_STRING = 1
    AST_DISJ = 2
    AST_CONCAT = 3
    AST_CHAR = 4
    AST_CAPTURE = 5
    AST_REPEAT_EXACTLY = 6
    AST_REPEAT_EXACTLY_POSSESSIVE = 7
    AST_PERIOD = 8
    AST_ASSERT_START = 9
    AST_ASSERT_END = 10
    AST_ASSERT_WORD_BOUNDARY = 11
    AST_ASSERT_NOT_WORD_BOUNDARY = 12
    AST_MATCH = 13
    AST_ZEROONE_GREEDY = 14
    AST_ZEROONE_HUMBLE = 15
    AST_ZEROONE_POSSESSIVE = 16
    AST_STAR_GREEDY = 17
    AST_STAR_HUMBLE = 18
    AST_STAR_POSSESSIVE = 19
    AST_REPEAT_MAX_GREEDY = 20
    AST_REPEAT_MAX_HUMBLE = 21
    AST_REPEAT_MAX_POSSESSIVE = 22
    AST_RANGES = 23
    AST_INVRANGES = 24
    AST_ASSERT_POS_LOOKAHEAD = 25
    AST_ASSERT_NEG_LOOKAHEAD = 26
    AST_ASSERT_POS_LOOKBEHIND = 27
    AST_ASSERT_NEG_LOOKBEHIND = 28
    AST_FAIL = 29
    AST_BACKREFERENCE = 30
    AST_NAMED = 31
    AST_MODIFIER_SCOPE = 32
    AST_EMPTY = 33
    AST_CHAR_CONCAT = 34
    AST_STRING_CONCAT = 35

    ' used internally
    AST_ACTUAL = 36
    AST_PLUS_GREEDY = 37
    AST_PLUS_HUMBLE = 38
    MAX_AST_CODE = 38
End Enum

Private Enum AstNodeDescriptionConstant
    NODE_TYPE = 0
    NODE_LCHILD = 1
    NODE_RCHILD = 2
End Enum

Private Enum AstNodePropertiesConstant
    NODE_NONEMPTY = 1
    NODE_UNROLL = 2
    NODE_UNSAFE_REPEAT = 4
    NODE_LITERAL = 8 ' emits one CHAR or STRING, without saves
    NODE_NULLABLE = 16 ' may succeed without consuming, including assertions
End Enum

Private Enum AstTableDescriptionConstant
    AST_TABLE_OFFSET_BLEN = 0
    AST_TABLE_OFFSET_ESFS = 1
    AST_TABLE_ENTRY_LENGTH = 2
    AST_TABLE_LENGTH = AST_TABLE_ENTRY_LENGTH * (MAX_AST_CODE + 1)
End Enum

Private astTableInitialized As Boolean ' default-initialized to False

Private Enum AstDefaultValueConstant
    DEFAULT_QUANTIFIER_EXPANSION_LIMIT = 4096 ' additional Long words, both programs
End Enum

' ---- RegexUnicodeSupport ----

Private UnicodeInitialized As Boolean ' auto-initialized to False
Private RangeTablesInitialized As Boolean ' auto-initialized to False

Private Enum StaticDataDescriptionConstant
    AST_TABLE_START = 0

    RANGE_TABLE_DIGIT_START = AST_TABLE_START + AST_TABLE_LENGTH
    RANGE_TABLE_DIGIT_LENGTH = 2

    RANGE_TABLE_WHITE_START = RANGE_TABLE_DIGIT_START + RANGE_TABLE_DIGIT_LENGTH
    RANGE_TABLE_WHITE_LENGTH = 22

    RANGE_TABLE_WORDCHAR_START = RANGE_TABLE_WHITE_START + RANGE_TABLE_WHITE_LENGTH
    RANGE_TABLE_WORDCHAR_LENGTH = 8

    RANGE_TABLE_NOTDIGIT_START = RANGE_TABLE_WORDCHAR_START + RANGE_TABLE_WORDCHAR_LENGTH
    RANGE_TABLE_NOTDIGIT_LENGTH = 4

    RANGE_TABLE_NOTWHITE_START = RANGE_TABLE_NOTDIGIT_START + RANGE_TABLE_NOTDIGIT_LENGTH
    RANGE_TABLE_NOTWHITE_LENGTH = 24

    RANGE_TABLE_NOTWORDCHAR_START = RANGE_TABLE_NOTWHITE_START + RANGE_TABLE_NOTWHITE_LENGTH
    RANGE_TABLE_NOTWORDCHAR_LENGTH = 10

    UNICODE_CANON_LOOKUP_TABLE_START = RANGE_TABLE_NOTWORDCHAR_START + RANGE_TABLE_NOTWORDCHAR_LENGTH
    UNICODE_CANON_LOOKUP_TABLE_LENGTH = 65536

    UNICODE_CANON_RUNS_TABLE_START = UNICODE_CANON_LOOKUP_TABLE_START + UNICODE_CANON_LOOKUP_TABLE_LENGTH
    UNICODE_CANON_RUNS_TABLE_LENGTH = 718 ' Tools_RegexEngine: VBScript's case runs

    STATIC_DATA_LENGTH = UNICODE_CANON_RUNS_TABLE_START + UNICODE_CANON_RUNS_TABLE_LENGTH
End Enum

Private StaticData(0 To STATIC_DATA_LENGTH - 1) As Long

' ---- RegexRanges ----

' ---- RegexIdentifierSupport ----

Private Type StartLengthPair
    start As Long
    Length As Long
End Type

Private Type IdentifierTreeNode
    rbParent As Long
    rbChild(0 To 1) As Long ' 0 = left, 1 = right
    rbIsBlack As Boolean
    reference As StartLengthPair
    identifierId As Long
End Type

Private Type IdentifierTreeTy
    nEntries As Long
    root As Long
    bufferCapacity As Long
    Buffer() As IdentifierTreeNode
End Type

' ---- RegexLexer ----

' TODO: Make sure unexpected end of input is treated as an error everywhere.

' inputStr: the pattern being compiled.
' iEnd points to the last character, i.e. iEnd = Len(inputStr) - 1.
' iCurrent points to the current character.
' currentCharacter contains the value of the current character (16 bit between 0 and 2^16 - 1 = &HFFFF&, or LEXER_ENDOFINPUT).
' After the end of the input has been reached, currentCharacter = LEXER_ENDOFINPUT and iCurrent = iEnd.
' All fields are intended to be private to this module.
Private Type LexerContext
    iCurrent As Long
    iEnd As Long
    inputStr As String
    currentCharacter As Long
    identifierTree As IdentifierTreeTy
End Type

Private Type ReToken
    t As Long ' token type
    quantifierType As Long
    num As Long ' numeric value (character, count, id for named capture group, -1 for non-named capture group, modifiers for non-capture group)
    qmin As Long
    qmax As Long
End Type

Private Enum TokenQuantifierType
    QUANTIFIER_GREEDY = 1
    QUANTIFIER_HUMBLE = 2
    QUANTIFIER_POSSESSIVE = 3
End Enum

Private Enum TokenTypeIdType
    RETOK_EOF = 0
    RETOK_DISJUNCTION = 1
    RETOK_QUANTIFIER = 2
    RETOK_ASSERT_START = 3
    RETOK_ASSERT_END = 4
    RETOK_ASSERT_WORD_BOUNDARY = 5
    RETOK_ASSERT_NOT_WORD_BOUNDARY = 6
    RETOK_ASSERT_START_POS_LOOKAHEAD = 7
    RETOK_ASSERT_START_NEG_LOOKAHEAD = 8
    RETOK_ATOM_PERIOD = 9
    RETOK_ATOM_CHAR = 10
    RETOK_ATOM_DIGIT = 11                   ' assumptions in regexp compiler
    RETOK_ATOM_NOT_DIGIT = 12               ' -""-
    RETOK_ATOM_WHITE = 13                   ' -""-
    RETOK_ATOM_NOT_WHITE = 14               ' -""-
    RETOK_ATOM_WORD_CHAR = 15               ' -""-
    RETOK_ATOM_NOT_WORD_CHAR = 16           ' -""-
    RETOK_ATOM_BACKREFERENCE = 17
    RETOK_ATOM_START_CAPTURE_GROUP = 18
    RETOK_ATOM_START_NONCAPTURE_GROUP = 19
    RETOK_ATOM_START_CHARCLASS = 20
    RETOK_ATOM_START_CHARCLASS_INVERTED = 21
    RETOK_ASSERT_START_POS_LOOKBEHIND = 22
    RETOK_ASSERT_START_NEG_LOOKBEHIND = 23
    RETOK_ATOM_START_ATOMIC_GROUP = 24
    RETOK_ATOM_END = 25 ' closing parenthesis
        ' (ends (POS|NEG)_LOOK(AHEAD|BEHIND), CAPTURE_GROUP, NONCAPTURE_GROUP, ATOMIC_GROUP)
    RETOK_UNBOUNDED_MODIFIER = 26
End Enum

' Returned by input reading function after end of input has been reached
' Since our characters are 16 bit, converted to a positive Long value, and Long is 32 bit, -1 is free to use for us.
Private Const LEXER_ENDOFINPUT As Long = -1

Private Enum LexerUnicodeCodepointConstant
    UNICODE_EXCLAMATION = 33  ' !
    UNICODE_DOLLAR = 36  ' $
    UNICODE_LPAREN = 40  ' (
    UNICODE_RPAREN = 41  ' )
    UNICODE_STAR = 42  ' *
    UNICODE_PLUS = 43  ' +
    UNICODE_COMMA = 44  ' ,
    UNICODE_MINUS = 45  ' -
    UNICODE_PERIOD = 46  ' .
    UNICODE_0 = 48  ' 0
    UNICODE_1 = 49  ' 1
    UNICODE_7 = 55  ' 7
    UNICODE_9 = 57  ' 9
    UNICODE_COLON = 58  ' :
    UNICODE_LT = 60  ' <
    UNICODE_EQUALS = 61  ' =
    UNICODE_GT = 62  ' >
    UNICODE_QUESTION = 63  ' ?
    UNICODE_UC_A = 65  ' A
    UNICODE_UC_B = 66  ' B
    UNICODE_UC_D = 68  ' D
    UNICODE_UC_F = 70  ' F
    UNICODE_UC_S = 83  ' S
    UNICODE_UC_W = 87  ' W
    UNICODE_UC_Z = 90  ' Z
    UNICODE_LBRACKET = 91  ' [
    UNICODE_BACKSLASH = 92  ' \
    UNICODE_RBRACKET = 93  ' ]
    UNICODE_CARET = 94  ' ^
    UNICODE_LC_A = 97  ' a
    UNICODE_LC_B = 98  ' b
    UNICODE_LC_C = 99  ' c
    UNICODE_LC_D = 100  ' d
    UNICODE_LC_F = 102  ' f
    UNICODE_LC_I = 105  ' i
    UNICODE_LC_M = 109  ' m
    UNICODE_LC_N = 110  ' n
    UNICODE_LC_R = 114  ' r
    UNICODE_LC_S = 115  ' s
    UNICODE_LC_T = 116  ' t
    UNICODE_LC_U = 117  ' u
    UNICODE_LC_V = 118  ' v
    UNICODE_LC_W = 119  ' w
    UNICODE_LC_X = 120  ' x
    UNICODE_LC_Z = 122  ' z
    UNICODE_LCURLY = 123  ' {
    UNICODE_PIPE = 124  ' |
    UNICODE_RCURLY = 125  ' }
    UNICODE_CP_ZWNJ = &H200C& ' zero-width non-joiner
    UNICODE_CP_ZWJ = &H200D&  ' zero-width joiner
End Enum

' ---- RegexCompiler ----

' The last word of each parse stack frame indicates the type t of the frame.
' t > 0 -> capturing group
'   In this case, t indicates the number of the capture.
' t = - AST_ASSERT_POS_LOOKAHEAD -> lookahead                                         |
' t = - AST_ASSERT_NEG_LOOKAHEAD -> lookbehind                                        |
' t = - AST_ASSERT_POS_LOOKBEHIND -> lookahead                                        |
' t = - AST_ASSERT_NEG_LOOKBEHIND -> lookbehind                                       |
' t = - (MAX_AST_CODE + 1) -> atomic group                     PSF_ATOMIC             |
' t = - (MAX_AST_CODE + 2) -> non-capturing group              PSF_NONCAPTURE         | PSF_MIN_EXPLICIT   | PSF_MAX_WITH_MODIFIERS
' t = - (MAX_AST_CODE + 3) -> modifier scope not ending at |   PSF_MODSCOPE_SPANNING                       |
' t = - (MAX_AST_CODE + 4) -> modifier scope ending at |       PSF_MODSCOPE_LOCAL                          |
Private Enum ParseStackFrameTypeConstant
    PSF_ATOMIC = -(MAX_AST_CODE + 1)

    PSF_NONCAPTURE = -(MAX_AST_CODE + 2)
    PSF_MAX_WITH_MODIFIERS = PSF_NONCAPTURE
    PSF_MIN_EXPLICIT = PSF_NONCAPTURE

    PSF_MODSCOPE_SPANNING = -(MAX_AST_CODE + 3)
    PSF_MODSCOPE_LOCAL = -(MAX_AST_CODE + 4)

    PSF_NONE = LONG_MIN ' not a valid stack frame type, for indicating nothing has been handled

    HANDLE_IMPLICIT_LOCAL = PSF_MODSCOPE_LOCAL
    HANDLE_IMPLICIT = PSF_MODSCOPE_SPANNING
    HANDLE_UP_TO_EXPLICIT = LONG_MAX
End Enum

' ---- RegexMatcherCommon ----

Private Enum MatcherCommonConstant
    MATCHER_ENDOFINPUT = -1
End Enum

Private Type CapturesTy
    nNumberedCaptures As Long
    nNamedCaptures As Long
    entireMatch As StartLengthPair
    numberedCaptures() As StartLengthPair
    namedCaptures() As Long
End Type

Private Type LiteralMatcherTy
    isInitialized As Boolean
    isLiteral As Boolean
    text As String
    startAnchorOp As Long
    endAnchorOp As Long
End Type

Private Type InputBufferTy
    bytes() As Byte
    Length As Long ' UTF-16 code units, not bytes
    windowStart As Long ' inclusive, zero-based UTF-16 position
    windowEnd As Long ' exclusive
    Capacity As Long ' target window size in bytes
End Type

Private Type LineStartSearchTy
    initialized As Boolean
    nextLf As Long
    nextCr As Long
    nextLs As Long
    nextPs As Long
End Type

Private Const INPUT_BUFFER_INITIAL_BYTES As Long = 1024
Private Const INPUT_BUFFER_MAX_BYTES As Long = 65536

' ---- RegexDfsMatcher ----

Private Enum DfsMatcherSharedConstant
    DEFAULT_STEPS_LIMIT = 100000000
End Enum

Private Enum DfsMatcherPrivateConstant
    DEFAULT_MINIMUM_THREADSTACK_CAPACITY = 16
    Q_NONE = -2
    DFS_MATCHER_STACK_MINIMUM_CAPACITY = 16
End Enum

Private Type DfsMatcherStackFrame
    master As Long
    capturesStackState As Long
    qStackLength As Long
    pc As Long
    sp As Long
    pcLandmark As Long
    spDelta As Long
    q As Long
    qTop As Long
End Type

Private Type DfsMatcherStack
    Buffer() As DfsMatcherStackFrame
    Capacity As Long
    Length As Long
End Type

Private Type DfsMatcherContext
    matcherStack As DfsMatcherStack
    capturesStack As ArrayBuffer
    qstack As ArrayBuffer
    nProperCapturePoints As Long
    nCapturePoints As Long ' capture points including slots for named captures

    master As Long

    capturesRequireCoW As Boolean
    qTop As Long
End Type

' ---- RegexNfaThreadPool ----

Private Type ThreadSetNode
    conditions As Long ' DFA: next-character categories already explored here
    pc As Long
    strOffset As Long

    rbParent As Long
    rbChild(0 To 1) As Long ' 0 = left, 1 = right
    rbIsBlack As Boolean
End Type

Private Type ThreadSetBuffer
    Capacity As Long
    nUsed As Long
    buf() As ThreadSetNode
End Type

' ---- RegexNfaMatcher ----

Private Type ThreadListEntry
    nxt As Long
    pc As Long
    strOffset As Long
    captureFrame As Long
End Type

Private Type ThreadListsBuffer
    buf() As ThreadListEntry
    Capacity As Long
End Type

Private Type CaptureFrameListBuffer
    buf() As Long
    frameSize As Long
    capacityInFrames As Long
    topUnused As Long
End Type

Private Type NfaBuffers
    thrdLists As ThreadListsBuffer
    thrdSetBuffer As ThreadSetBuffer
    cflBuffer As CaptureFrameListBuffer
End Type

Private Enum NfaMatcherPrivateConstant
    ' We maintain two lists at the same time, an active one and an incative one.
    ' Hence we initially allocate buffers of 2 * DEFAULT_MINIMUM_THREADLIST_CAPACITY
    '   for both lists on the one hand and both sets on the other hand.
    DEFAULT_MINIMUM_THREADLIST_CAPACITY = 16
End Enum

' ---- RegexDfaMatcher ----

Private Enum DfaMatcherPrivateConstant
    ' Disjoint categories of the next character. Conditions are sets of these
    ' categories, so subtraction can retain just the contexts not yet visited.
    DFA_ASSERT_EXPECT_WORDCHAR = 1
    DFA_ASSERT_EXPECT_OTHER = 2
    DFA_ASSERT_EXPECT_LINE_TERMINATOR = 4
    DFA_ASSERT_EXPECT_EOI = 8
    DFA_ASSERT_EXPECT_NOT_WORDCHAR = 14
    DFA_ASSERT_ALL = 15
    DFA_STATE_TABLE_CAPACITY = 1024
    DFA_TRANSITION_TABLE_CAPACITY = 4096
    DFA_STATE_BUFFER_LIMIT = 65536 ' Longs; a single working state may exceed this
End Enum

Private Enum DfaMode
    DFA_MODE_NORMAL = 0
    DFA_MODE_FINISH_EAGERLY = 1
    DFA_MODE_EXTENSIVE = 2
End Enum

Private Type TransitionTableEntry
    hashRank As Long
    charCode As Long
    sourceStateId As Long
    targetStateId As Long
End Type

Private Type StateHashTableEntry
    hash As Long
    statePtr As Long
    context As Long
End Type

Private Type StateStructure
    literal As LiteralMatcherTy
    tablesInitialized As Boolean
    ' Each serialized state is [stateId, wordCount, words...]. Words contain
    ' instruction positions, plus STRING offsets or pending assertion operands.
    stateListsBuffer As ArrayBuffer
    transitionTablePrime As Long
    stateHashTableMask As Long
    transitionTableCapacity As Long
    transitionTableCount As Long
    stateListPtrs() As Long ' used for mapping stateId's to stateListPtr's
    stateHashTable() As StateHashTableEntry ' used determining whether a state already exists
    transitionTable() As TransitionTableEntry
    nextFreeStateId As Long
    multiline As Boolean
    dotAll As Boolean
End Type

Private Enum ActionConstant
    ACTION_FINISH = &H80000000
    ACTION_SET_LAST_MATCH_PREV = &H40000000
    ACTION_SET_LAST_MATCH_CUR = &H20000000
    ACTION_MASK = &HE0000000
End Enum

' ---- RegexReplace ----

Private Enum ReplType
    REPL_END = 0
    REPL_DOLLAR = 1
    REPL_SUBSTR = 2
    REPL_PREFIX = 3
    REPL_SUFFIX = 4
    REPL_ACTUAL = 5
    REPL_NUMBERED = 6
    REPL_NAMED = 7
End Enum

' ---- StaticRegex ----

Public Type RegexTy
    pattern As String
    bytecode() As Long
    isCaseInsensitive As Long
    stepsLimit As Long ' DFS execution limit; does not affect engine selection
End Type

Private Enum DfaStateStructInitConstants
    DFA_IS_INITIALIZED = 1
    DFA_MULTILINE = 2
    DFA_DOTALL = 4
    DFA_CASE_INSENSITIVE = 8
End Enum

' A format is compiled for the regex used to resolve its capture references.
Public Type FormatTy
    text As String
    parsed() As Long
End Type

Public Type MatcherStateTy
    localMatch As Boolean
    multiline As Boolean
    dotAll As Boolean
    dfaStateStructInitState As Integer
    dfaPattern As String
    current As Long
    captures As CapturesTy
    context As DfsMatcherContext
    dfaStateStruct As StateStructure
End Type

' ==== string-level API ====
'-------------------------------------------------------
' Function: RegexEngineTest
' Purpose:  True when the pattern matches somewhere in the text
'
' Parameters:
'   Pattern    - the regular expression
'   Text       - the text to search
'   IgnoreCase - True for a case-insensitive search. Default False
'   MultiLine  - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   Boolean - True when there is a match
'
' Usage:
'   If RegexEngineTest("^\d+$", s) Then Debug.Print "digits only"
'-------------------------------------------------------
Public Function RegexEngineTest(ByVal Pattern As String, ByVal Text As String, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As Boolean
    Dim Rx As RegexTy
    Dim St As MatcherStateTy

    CompileForApi Rx, Pattern, IgnoreCase
    InitializeMatcherState St, localMatch:=True, multiline:=MultiLine
    RegexEngineTest = NextMatch(St, Rx, Text)
End Function

'-------------------------------------------------------
' Function: RegexEngineExecute
' Purpose:  The matches of a pattern, as RegExp.Execute finds them
'
' Description:
'   Returns a 0-based array with one element per match; each element is
'   a 0-based array: (0) the matched text, (1) its FirstIndex (0-based,
'   as RegExp's), (2) its length, (3) a 0-based array of the sub-match
'   texts (Empty for a group that took no part in the match), or an
'   empty array when the pattern has no groups. No match: an empty
'   array (UBound -1).
'
' Parameters:
'   Pattern      - the regular expression
'   Text         - the text to search
'   GlobalSearch - True for every match, False for the first only. Default True
'   IgnoreCase   - True for a case-insensitive search. Default False
'   MultiLine    - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   Variant - the array of matches
'
' Usage:
'   m = RegexEngineExecute("(\d)(\d)", "a12 b34")
'   Debug.Print m(1)(0), m(1)(1), m(1)(3)(0)    ' "34", 5, "3"
'-------------------------------------------------------
Public Function RegexEngineExecute(ByVal Pattern As String, ByVal Text As String, _
    Optional ByVal GlobalSearch As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As Variant
    Dim Rx As RegexTy
    Dim St As MatcherStateTy
    Dim Found() As Variant
    Dim n As Long

    CompileForApi Rx, Pattern, IgnoreCase
    InitializeMatcherState St, localMatch:=Not GlobalSearch, multiline:=MultiLine
    ReDim Found(0 To 15)
    Do While NextMatch(St, Rx, Text)
        If n > UBound(Found) Then ReDim Preserve Found(0 To 2 * n)
        Found(n) = MatchAsArray(St, Text)
        n = n + 1
    Loop
    If n = 0 Then
        RegexEngineExecute = Array()
    Else
        ReDim Preserve Found(0 To n - 1)
        RegexEngineExecute = Found
    End If
End Function

'-------------------------------------------------------
' Function: RegexEngineReplace
' Purpose:  Replaces the matches of a pattern, as RegExp.Replace does
'
' Parameters:
'   Pattern       - the regular expression
'   Text          - the text to search
'   Replacement   - the replacement; $1-$99, $&, $`, $' and $$ as in RegExp
'   GlobalReplace - True replaces every match, False the first only. Default True
'   IgnoreCase    - True for a case-insensitive search. Default False
'   MultiLine     - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   String - the text after replacement; Text unchanged when nothing matches
'
' Usage:
'   s = RegexEngineReplace("\s+", "a  b   c", " ")      ' "a b c"
'-------------------------------------------------------
Public Function RegexEngineReplace(ByVal Pattern As String, ByVal Text As String, _
    ByVal Replacement As String, _
    Optional ByVal GlobalReplace As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As String
    Dim Ms As Variant
    Dim Result As String
    Dim Last As Long
    Dim i As Long

    Ms = RegexEngineExecute(Pattern, Text, GlobalReplace, IgnoreCase, MultiLine)
    Last = 1
    For i = 0 To UBound(Ms)
        Result = Result & Mid$(Text, Last, Ms(i)(1) + 1 - Last) & FillInVbs(Ms(i), Replacement, Text)
        Last = Ms(i)(1) + Ms(i)(2) + 1
    Next i
    RegexEngineReplace = Result & Mid$(Text, Last)
End Function

'-------------------------------------------------------
' Function: NextMatch
' Purpose:  The engine's MatchNext, raising error 7 when a search runs away
'
' Description:
'   The backtracking matcher gives up after its step limit. MatchNext then
'   reports "no match" unless asked to raise; this asks, and turns the
'   engine's step-limit error into 7 ("Out of memory"), which RegExp raises
'   when its own backtracking runs away.
'
' Parameters:
'   St   - the matcher state
'   Rx   - the compiled regex
'   Text - the text searched
'
' Returns:
'   Boolean - True when a further match was found
'
' Usage:
'   Private: Do While NextMatch(St, Rx, Text)
'-------------------------------------------------------
Private Function NextMatch(ByRef St As MatcherStateTy, ByRef Rx As RegexTy, ByRef Text As String) As Boolean
    On Error GoTo Failed
    NextMatch = MatchNext(St, Rx, Text, raiseOnLimit:=True)
    Exit Function
Failed:
    If Err.Number = REGEX_ERR_STEP_LIMIT Then
        Err.Raise VBS_OUT_OF_MEMORY, MODULE_NAME, "Out of memory (the search passed the engine's step limit)"
    End If
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

'-------------------------------------------------------
' Sub: CompileForApi
' Purpose:  Compiles a VBScript pattern for the string-level API
'
' Description:
'   Translates the pattern from VBScript's syntax to the engine's
'   (VbsToEngine), which raises VBScript's own error for a pattern
'   VBScript rejects. An error the engine still raises becomes 5017.
'
' Parameters:
'   Rx         - receives the compiled regex
'   Pattern    - the regular expression, VBScript syntax
'   IgnoreCase - True for a case-insensitive regex
'
' Usage:
'   Private: CompileForApi Rx, "\d+", False
'-------------------------------------------------------
Private Sub CompileForApi(ByRef Rx As RegexTy, ByVal Pattern As String, ByVal IgnoreCase As Boolean)
    Dim Translated As String

    Translated = VbsToEngine(Pattern)
    On Error GoTo EngineRejected
    InitializeRegex Rx, Translated, caseInsensitive:=IgnoreCase
    Exit Sub
EngineRejected:
    Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
End Sub

'-------------------------------------------------------
' Function: VbsToEngine
' Purpose:  A VBScript.RegExp pattern rewritten in the engine's syntax
'
' Description:
'   Reads the pattern as VBScript does and writes what the engine needs for the same
'   matches (measured 26-11-23):
'     .        any character but LF            -> [^\n]
'     \s \S    only [\t\n\v\f\r ] are spaces   -> that class, inside or
'                                                 outside [...]
'     \n (1-9) a back reference when that many groups are open so far
'              (two digits first); otherwise octal, up to 3 digits and
'              255 (\400 is \40 then 0); \8 \9 are the digits
'     \0...    octal the same way
'     \x \u    without 2 / 4 hex digits: the letter itself
'     \cX      X a letter: control character; \c at the end: NUL;
'              \c before another character: never matches
'     \k \p... any other escaped letter is the letter itself
'     {        a quantifier only as {n}, {n,} or {n,m}; otherwise literal
'     [ ] ...  a ] right after [ or [^ is literal; after a class escape
'              (\d, \s...) a - is literal
'   It raises VBScript's errors: 5017 syntax error (unbalanced ")",
'   {n,m} with n > m, a trailing \), 5018 unexpected quantifier (nothing
'   to repeat, or a quantifier after a quantifier), 5019 expected "]",
'   5020 expected ")", 5021 invalid range in a character set.
'   What the engine has and VBScript has not - lookbehind, named
'   groups, (?i) - passes through unchanged.
'
' Parameters:
'   Pattern - the pattern, VBScript syntax
'
' Returns:
'   String - the same pattern in the engine's syntax
'
' Usage:
'   Private: s = VbsToEngine("a.b")    ' "a[^\n]b"
'-------------------------------------------------------
Private Function VbsToEngine(ByVal Pattern As String) As String
    Dim Out As String
    Dim i As Long
    Dim n As Long
    Dim c As String
    Dim Opened As Long
    Dim Depth As Long
    Dim Prev As Long        ' what the last token was: PREV_NONE, PREV_ATOM, PREV_QUANT, PREV_LAZY
    Dim Q As String

    n = Len(Pattern)
    i = 1
    Prev = PREV_NONE
    Do While i <= n
        c = Mid$(Pattern, i, 1)
        Select Case c
            Case "\"
                If i = n Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                Out = Out & EscapeOutside(Pattern, i, Opened, Prev)
            Case "."
                Out = Out & "[^\n]"
                Prev = PREV_ATOM
                i = i + 1
            Case "["
                Out = Out & TranslateClass(Pattern, i)
                Prev = PREV_ATOM
            Case "("
                Depth = Depth + 1
                Prev = PREV_NONE
                If Mid$(Pattern, i + 1, 1) <> "?" Then
                    Opened = Opened + 1
                    Out = Out & c
                    i = i + 1
                Else
                    ' (?: (?= (?! (?<= (?<! (?<name>: copied as one token; any
                    ' other (? goes to the engine as it is
                    Select Case Mid$(Pattern, i + 2, 1)
                        Case ":", "=", "!"
                            Out = Out & Mid$(Pattern, i, 3)
                            i = i + 3
                        Case "<"
                            If Mid$(Pattern, i + 3, 1) = "=" Or Mid$(Pattern, i + 3, 1) = "!" Then
                                Out = Out & Mid$(Pattern, i, 4)
                                i = i + 4
                            Else
                                ' a named group is numbered too; no > is
                                ' VBScript's syntax error, not "expected )"
                                If InStr(i + 3, Pattern, ">") = 0 Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                                Opened = Opened + 1
                                Out = Out & Mid$(Pattern, i, 3)
                                i = i + 3
                            End If
                        Case ""
                            Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                        Case Else
                            Out = Out & "(?"
                            i = i + 2
                    End Select
                End If
            Case ")"
                If Depth = 0 Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                Depth = Depth - 1
                Out = Out & c
                Prev = PREV_ATOM
                i = i + 1
            Case "*", "+", "?"
                If Prev = PREV_QUANT And c = "?" Then
                    Prev = PREV_LAZY
                ElseIf Prev = PREV_ATOM Then
                    Prev = PREV_QUANT
                Else
                    Err.Raise VBS_QUANTIFIER, MODULE_NAME, "Unexpected quantifier"
                End If
                Out = Out & c
                i = i + 1
            Case "{"
                Q = BraceQuantifier(Pattern, i)
                If Len(Q) = 0 Then
                    Out = Out & "\{"
                    Prev = PREV_ATOM
                    i = i + 1
                ElseIf Prev = PREV_ATOM Then
                    Out = Out & Q
                    Prev = PREV_QUANT
                Else
                    Err.Raise VBS_QUANTIFIER, MODULE_NAME, "Unexpected quantifier"
                End If
            Case "}", "]"
                Out = Out & "\" & c
                Prev = PREV_ATOM
                i = i + 1
            Case "^", "$"
                Out = Out & c
                Prev = PREV_NONE
                i = i + 1
            Case "|"
                Out = Out & c
                Prev = PREV_NONE
                i = i + 1
            Case Else
                Out = Out & c
                Prev = PREV_ATOM
                i = i + 1
        End Select
    Loop
    If Depth > 0 Then Err.Raise VBS_PAREN, MODULE_NAME, "Expected ')' in regular expression"
    VbsToEngine = Out
End Function

'-------------------------------------------------------
' Function: EscapeOutside
' Purpose:  One escape outside a character class, translated
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past the escape
'   Opened  - the groups opened so far (for back references)
'   Prev    - set to what the escape is: PREV_ATOM or PREV_NONE (\b \B)
'
' Returns:
'   String - the escape in the engine's syntax
'
' Usage:
'   Private: Out = Out & EscapeOutside(Pattern, i, Opened, Prev)
'-------------------------------------------------------
Private Function EscapeOutside(ByRef Pattern As String, ByRef i As Long, ByVal Opened As Long, ByRef Prev As Long) As String
    Dim d As String
    Dim Two As Long

    d = Mid$(Pattern, i + 1, 1)
    Prev = PREV_ATOM
    Select Case d
        Case "s"
            EscapeOutside = "[" & VBS_SPACES & "]"
            i = i + 2
        Case "S"
            EscapeOutside = "[^" & VBS_SPACES & "]"
            i = i + 2
        Case "b", "B"
            EscapeOutside = "\" & d
            Prev = PREV_NONE
            i = i + 2
        Case "1" To "9"
            Two = 0
            If Mid$(Pattern, i + 2, 1) Like "#" Then Two = CLng(Mid$(Pattern, i + 1, 2))
            If Two >= 10 And Two <= Opened Then
                EscapeOutside = "(?:\" & Two & ")"
                i = i + 3
            ElseIf CLng(d) <= Opened Then
                EscapeOutside = "(?:\" & d & ")"
                i = i + 2
            Else
                EscapeOutside = OctalOrDigit(Pattern, i)
            End If
        Case "0"
            EscapeOutside = OctalOrDigit(Pattern, i)
        Case Else
            EscapeOutside = CommonEscape(Pattern, i, False)
    End Select
End Function

'-------------------------------------------------------
' Function: TranslateClass
' Purpose:  One [...] class, translated
'
' Description:
'   A ] right after [ or [^ is a literal; \s is VBS_SPACES; \S makes the
'   class a group, (?:[...]|[^spaces]) or, negated,
'   (?:(?![...])[spaces]); digits are octal; a range ending in a class
'   escape, or running backwards, raises 5021; a - after a class escape
'   is literal; no closing ] raises 5019.
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the [; moved past the ]
'
' Returns:
'   String - the class in the engine's syntax
'
' Usage:
'   Private: Out = Out & TranslateClass(Pattern, i)
'-------------------------------------------------------
Private Function TranslateClass(ByRef Pattern As String, ByRef i As Long) As String
    Dim Items As String
    Dim Negated As Boolean
    Dim NotSpace As Boolean
    Dim n As Long
    Dim c As String
    Dim Lo As Long          ' code of the last single character, -1 after a class escape or at the start
    Dim Hi As Long
    Dim Piece As String
    Dim First As Boolean

    n = Len(Pattern)
    i = i + 1
    If Mid$(Pattern, i, 1) = "^" Then
        Negated = True
        i = i + 1
    End If
    First = True
    Lo = -1
    Do
        If i > n Then Err.Raise VBS_BRACKET, MODULE_NAME, "Expected ']' in regular expression"
        c = Mid$(Pattern, i, 1)
        If c = "]" And Not First Then Exit Do
        First = False
        If c = "-" And Lo >= 0 And i < n And Mid$(Pattern, i + 1, 1) <> "]" Then
            ' a range: Lo - next atom
            i = i + 1
            Hi = ClassAtom(Pattern, i, Piece)
            If Hi < 0 Then Err.Raise VBS_RANGE, MODULE_NAME, "Invalid range in character set"
            If Hi < Lo Then Err.Raise VBS_RANGE, MODULE_NAME, "Invalid range in character set"
            Items = Items & "-" & Piece
            Lo = -1
        ElseIf c = "-" Then
            Items = Items & "\-"
            Lo = AscW(c)
            i = i + 1
        ElseIf c = "\" And Mid$(Pattern, i + 1, 1) = "S" Then
            NotSpace = True
            Lo = -1
            i = i + 2
        Else
            Lo = ClassAtom(Pattern, i, Piece)
            Items = Items & Piece
        End If
    Loop
    i = i + 1
    If Not NotSpace Then
        TranslateClass = "[" & IIf(Negated, "^", "") & Items & "]"
    ElseIf Negated Then
        If Len(Items) = 0 Then
            TranslateClass = "[" & VBS_SPACES & "]"
        Else
            TranslateClass = "(?:(?![" & Items & "])[" & VBS_SPACES & "])"
        End If
    ElseIf Len(Items) = 0 Then
        TranslateClass = "[^" & VBS_SPACES & "]"
    Else
        TranslateClass = "(?:[" & Items & "]|[^" & VBS_SPACES & "])"
    End If
End Function

'-------------------------------------------------------
' Function: ClassAtom
' Purpose:  One item of a class: a character or a class escape
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the item; moved past it
'   Piece   - receives the item in the engine's syntax
'
' Returns:
'   Long - the character code, or -1 for a class escape (\d \w \s...)
'
' Usage:
'   Private: Lo = ClassAtom(Pattern, i, Piece)
'-------------------------------------------------------
Private Function ClassAtom(ByRef Pattern As String, ByRef i As Long, ByRef Piece As String) As Long
    Dim c As String
    Dim d As String

    c = Mid$(Pattern, i, 1)
    If c <> "\" Then
        Select Case c
            Case "[", "]", "^", "-", "\"
                Piece = "\" & c
            Case Else
                Piece = c
        End Select
        ClassAtom = AscW(c) And &HFFFF&
        i = i + 1
        Exit Function
    End If
    If i = Len(Pattern) Then Err.Raise VBS_BRACKET, MODULE_NAME, "Expected ']' in regular expression"
    d = Mid$(Pattern, i + 1, 1)
    Select Case d
        Case "d", "D", "w", "W"
            Piece = "\" & d
            ClassAtom = -1
            i = i + 2
        Case "s"
            Piece = VBS_SPACES
            ClassAtom = -1
            i = i + 2
        Case "b"
            Piece = "\x08"
            ClassAtom = 8
            i = i + 2
        Case "0" To "9"
            Piece = OctalOrDigit(Pattern, i)
            ClassAtom = CodeOf(Piece)
        Case "c", "C"   ' measured: \C is the same control escape as \c
            If Mid$(Pattern, i + 2, 1) Like "[A-Za-z]" Then
                Piece = CommonEscape(Pattern, i, True)
                ClassAtom = CodeOf(Piece)
            ElseIf Mid$(Pattern, i + 2, 1) = "]" Then
                ' \c before ]: the class holds ], and that same ] closes it
                ' (measured: [\c]x matches "]x", [a\c] matches "a" and "]")
                Piece = "\]"
                ClassAtom = 93
                i = i + 2
            Else
                ' \c before another non-letter: the \c is dropped (measured: [\c1] matches 1)
                i = i + 2
                ClassAtom = ClassAtom(Pattern, i, Piece)
            End If
        Case Else
            Piece = CommonEscape(Pattern, i, True)
            ClassAtom = CodeOf(Piece)
    End Select
End Function

'-------------------------------------------------------
' Function: CommonEscape
' Purpose:  \x \u \c and the identity escapes, in or out of a class
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past the escape
'   InClass - True inside [...]
'
' Returns:
'   String - the escape in the engine's syntax (a \xHH / \uHHHH, a
'            control escape, a literal or an escaped syntax character)
'
' Usage:
'   Private: s = CommonEscape(Pattern, i, False)
'-------------------------------------------------------
Private Function CommonEscape(ByRef Pattern As String, ByRef i As Long, ByVal InClass As Boolean) As String
    Dim d As String
    Dim h As String

    d = Mid$(Pattern, i + 1, 1)
    Select Case d
        Case "d", "D", "w", "W", "n", "r", "t", "f", "v"
            CommonEscape = "\" & d
            i = i + 2
        Case "x"
            h = Mid$(Pattern, i + 2, 2)
            If h Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                CommonEscape = "\x" & h
                i = i + 4
            Else
                CommonEscape = "x"
                i = i + 2
            End If
        Case "u"
            h = Mid$(Pattern, i + 2, 4)
            If h Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                CommonEscape = "\u" & h
                i = i + 6
            Else
                CommonEscape = "u"
                i = i + 2
            End If
        Case "c", "C"   ' measured: \CJ, \C, \C1 and [\C1] act as their \c forms
            h = Mid$(Pattern, i + 2, 1)
            If h Like "[A-Za-z]" Then
                CommonEscape = "\x" & Right$("0" & Hex$(AscW(h) And 31), 2)
                i = i + 3
            ElseIf Len(h) = 0 Then
                CommonEscape = "\x00"
                i = i + 2
            Else
                CommonEscape = "(?!)"     ' measured: \c1 and \c_ never match
                i = i + 2
            End If
        Case Else
            ' any other escaped character is itself; the engine gets it
            ' escaped only where it is syntax there
            If InStr("^$\.*+?()[]{}|", d) > 0 Then
                CommonEscape = "\" & d
            ElseIf InClass And d = "-" Then
                CommonEscape = "\-"
            Else
                CommonEscape = d
            End If
            i = i + 2
    End Select
End Function

'-------------------------------------------------------
' Function: OctalOrDigit
' Purpose:  \ and digits read as an octal escape, or \8 \9 as the digit
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past what is read
'
' Returns:
'   String - "\xHH" for an octal escape (up to 3 digits, at most 255),
'            or "8" / "9"
'
' Usage:
'   Private: s = OctalOrDigit("\101", i)    ' "\x41"
'-------------------------------------------------------
Private Function OctalOrDigit(ByRef Pattern As String, ByRef i As Long) As String
    Dim v As Long
    Dim k As Long
    Dim d As String

    d = Mid$(Pattern, i + 1, 1)
    If d = "8" Or d = "9" Then
        OctalOrDigit = d
        i = i + 2
        Exit Function
    End If
    i = i + 1
    Do While k < 3
        d = Mid$(Pattern, i, 1)
        If Not d Like "[0-7]" Then Exit Do
        If v * 8 + CLng(d) > 255 Then Exit Do
        v = v * 8 + CLng(d)
        k = k + 1
        i = i + 1
    Loop
    OctalOrDigit = "\x" & Right$("0" & Hex$(v), 2)
End Function

'-------------------------------------------------------
' Function: BraceQuantifier
' Purpose:  A {n}, {n,} or {n,m} quantifier at a position, translated
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the {; moved past the } when it is one
'
' Returns:
'   String - the quantifier for the engine, or "" when the { is a
'            literal (anything but {n}, {n,} or {n,m}). Raises 5017
'            when n > m. A bound over 2^31 - 1 has no limit (max) or
'            never matches (min).
'
' Usage:
'   Private: q = BraceQuantifier(Pattern, i)
'-------------------------------------------------------
Private Function BraceQuantifier(ByRef Pattern As String, ByRef i As Long) As String
    Dim j As Long
    Dim MinTxt As String
    Dim MaxTxt As String
    Dim HasComma As Boolean
    Dim c As String
    Dim MinV As Double
    Dim MaxV As Double

    j = i + 1
    Do
        c = Mid$(Pattern, j, 1)
        If c Like "#" Then
            If HasComma Then MaxTxt = MaxTxt & c Else MinTxt = MinTxt & c
        ElseIf c = "," And Not HasComma Then
            HasComma = True
        ElseIf c = "}" Then
            Exit Do
        Else
            Exit Function           ' not a quantifier: a literal {
        End If
        j = j + 1
    Loop
    If Len(MinTxt) = 0 Then Exit Function
    MinV = CDbl(MinTxt)
    If Len(MaxTxt) > 0 Then
        MaxV = CDbl(MaxTxt)
        If MaxV < MinV Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
    End If
    i = j + 1
    If MinV > 2147483647# Then
        BraceQuantifier = "{0}(?!)"
    ElseIf Not HasComma Then
        BraceQuantifier = "{" & MinTxt & "}"
    ElseIf Len(MaxTxt) = 0 Or MaxV > 2147483647# Then
        BraceQuantifier = "{" & CLng(MinV) & ",}"
    Else
        BraceQuantifier = "{" & CLng(MinV) & "," & CLng(MaxV) & "}"
    End If
End Function

'-------------------------------------------------------
' Function: CodeOf
' Purpose:  The character code a translated single-character piece stands for
'
' Parameters:
'   Piece - "\xHH", "\uHHHH", "\n" and the like, "\c" for an escaped c, or a character
'
' Returns:
'   Long - its code
'
' Usage:
'   Private: n = CodeOf("\x41")    ' 65
'-------------------------------------------------------
Private Function CodeOf(ByVal Piece As String) As Long
    If Left$(Piece, 2) = "\x" Or Left$(Piece, 2) = "\u" Then
        CodeOf = CLng("&H" & Mid$(Piece, 3))
    ElseIf Left$(Piece, 1) = "\" And Len(Piece) = 2 Then
        Select Case Mid$(Piece, 2, 1)
            Case "n": CodeOf = 10
            Case "r": CodeOf = 13
            Case "t": CodeOf = 9
            Case "f": CodeOf = 12
            Case "v": CodeOf = 11
            Case Else: CodeOf = AscW(Mid$(Piece, 2, 1)) And &HFFFF&
        End Select
    Else
        CodeOf = AscW(Piece) And &HFFFF&
    End If
End Function

'-------------------------------------------------------
' Function: MatchAsArray
' Purpose:  The current match of a matcher state, as RegexEngineExecute returns it
'
' Parameters:
'   St   - the matcher state, just after a successful MatchNext
'   Text - the text searched
'
' Returns:
'   Variant - Array(Value, FirstIndex, Length, SubMatches)
'
' Usage:
'   Private: Found(n) = MatchAsArray(St, Text)
'-------------------------------------------------------
Private Function MatchAsArray(ByRef St As MatcherStateTy, ByRef Text As String) As Variant
    Dim Subs() As Variant
    Dim i As Long

    With St.captures
        If .nNumberedCaptures > 0 Then
            ReDim Subs(0 To .nNumberedCaptures - 1)
            For i = 0 To .nNumberedCaptures - 1
                With .numberedCaptures(i)
                    If .start > 0 Then Subs(i) = Mid$(Text, .start, .Length) Else Subs(i) = Empty
                End With
            Next i
            MatchAsArray = Array(Mid$(Text, .entireMatch.start, .entireMatch.Length), _
                .entireMatch.start - 1, .entireMatch.Length, Subs)
        Else
            MatchAsArray = Array(Mid$(Text, .entireMatch.start, .entireMatch.Length), _
                .entireMatch.start - 1, .entireMatch.Length, Array())
        End If
    End With
End Function

'-------------------------------------------------------
' Function: FillInVbs
' Purpose:  Fills a replacement in from one match, as RegExp.Replace does
'
' Description:
'   $$ a dollar sign, $& the match, $` the text before it, $' the text
'   after it, $n / $nn sub-match n (1 to 99: two digits when that
'   sub-match exists, else one). Any other $ is kept as it is.
'
' Parameters:
'   M           - one match, as RegexEngineExecute returns it
'   Replacement - the replacement
'   Text        - the text the match was found in
'
' Returns:
'   String - the filled-in replacement
'
' Usage:
'   Private: s = FillInVbs(Ms(0), "$2-$1", Text)
'-------------------------------------------------------
Private Function FillInVbs(ByRef M As Variant, ByVal Replacement As String, ByRef Text As String) As String
    Dim Result As String
    Dim Groups As Long
    Dim Ch As String
    Dim n As Long
    Dim i As Long

    Groups = UBound(M(3)) + 1
    i = 1
    Do While i <= Len(Replacement)
        Ch = Mid$(Replacement, i, 1)
        If Ch = "$" And i < Len(Replacement) Then
            Ch = Mid$(Replacement, i + 1, 1)
            Select Case Ch
                Case "$"
                    Result = Result & "$"
                    i = i + 2
                Case "&"
                    Result = Result & M(0)
                    i = i + 2
                Case "`"
                    Result = Result & Left$(Text, M(1))
                    i = i + 2
                Case "'"
                    Result = Result & Mid$(Text, M(1) + M(2) + 1)
                    i = i + 2
                Case "0" To "9"
                    n = 0
                    If Mid$(Replacement, i + 2, 1) Like "#" Then n = CLng(Mid$(Replacement, i + 1, 2))
                    If n >= 1 And n <= Groups Then
                        Result = Result & M(3)(n - 1)
                        i = i + 3
                    ElseIf CLng(Ch) >= 1 And CLng(Ch) <= Groups Then
                        Result = Result & M(3)(CLng(Ch) - 1)
                        i = i + 2
                    Else
                        Result = Result & "$"
                        i = i + 1
                    End If
                Case Else
                    Result = Result & "$"
                    i = i + 1
            End Select
        Else
            Result = Result & Ch
            i = i + 1
        End If
    Loop
    FillInVbs = Result
End Function

' ==== vba-regex engine procedures ====

'-------------------------------------------------------
' Sub: AppendStr
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'   s - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- StaticStringBuilder ----
' Append s to the string being built.
' s is taken by reference for performance reasons only. s will remain unchanged.
Private Sub AppendStr(ByRef sb As StaticStringBuilder, ByRef s As String)
    Dim Length As Long, nRequired As Long
    With sb
        Length = Len(s)
        If Length = 0 Then Exit Sub
        nRequired = .Length + Length
        If nRequired > .Capacity Then SwitchToLargerBuffer sb, nRequired
        Mid$(.Buffer(.Active), .Length + 1, Length) = s
        .Length = nRequired
    End With
End Sub

'-------------------------------------------------------
' Sub: Clear
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub Clear(ByRef sb As StaticStringBuilder)
    With sb
        .Active = 0
        .Buffer(0) = vbNullString
        .Buffer(1) = vbNullString
        .Capacity = 0
        .Length = 0
    End With
End Sub

'-------------------------------------------------------
' Function: GetLength
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetLength(ByRef sb As StaticStringBuilder) As Long
    GetLength = sb.Length
End Function

'-------------------------------------------------------
' Function: GetStr
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetStr(ByRef sb As StaticStringBuilder) As String
    With sb
        GetStr = Left$(.Buffer(.Active), .Length)
    End With
End Function

'-------------------------------------------------------
' Function: GetSubstr
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'   start - see vba-regex
'   Length - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetSubstr(ByRef sb As StaticStringBuilder, ByVal start As Long, ByVal Length As Long) As String
    Dim n As Long
    With sb
        n = .Length - start + 1
        If n <= 0 Then
            GetSubstr = vbNullString
            Exit Function
        End If
        If Length <= n Then n = Length
        GetSubstr = Mid$(.Buffer(.Active), start, n)
    End With
End Function

'-------------------------------------------------------
' Sub: SetMinimumCapacity
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'   MinimumCapacity - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub SetMinimumCapacity(ByRef sb As StaticStringBuilder, ByVal MinimumCapacity As Long)
    If MinimumCapacity >= 2 Then sb.MinimumCapacity = MinimumCapacity Else sb.MinimumCapacity = 2
End Sub

''' Private subroutines and functions

'-------------------------------------------------------
' Sub: SwitchToLargerBuffer
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'   nRequired - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub SwitchToLargerBuffer(ByRef sb As StaticStringBuilder, ByVal nRequired As Long)
    ' Allocate buffer that is able to hold nRequired characters.
    ' The new buffer size is calculated by repeatedly growing the current size by 50%.
    ' Copy string over to the new buffer.
    ' Deallocate the old buffer.
    With sb
        If .MinimumCapacity <= 1 Then .MinimumCapacity = STATIC_STRING_BUILDER_DEFAULT_MINIMUM_CAPACITY
        If .Capacity < .MinimumCapacity Then .Capacity = .MinimumCapacity
        Do
            If .Capacity >= nRequired Then Exit Do
            .Capacity = .Capacity + .Capacity \ 2
        Loop
        .Buffer(1 - .Active) = String(.Capacity, 0)
        Mid$(.Buffer(1 - .Active), 1, .Length) = .Buffer(.Active)
        .Buffer(.Active) = vbNullString
        .Active = 1 - .Active
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendLong
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- ArrayBuffer ----
Private Sub AppendLong(ByRef lab As ArrayBuffer, ByVal v As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 1
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendTwo
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendTwo(ByRef lab As ArrayBuffer, ByVal v1 As Long, ByVal v2 As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 2
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v1
        .Buffer(.Length + 1) = v2
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendThree
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'   v3 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendThree(ByRef lab As ArrayBuffer, ByVal v1 As Long, ByVal v2 As Long, ByVal v3 As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 3
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v1
        .Buffer(.Length + 1) = v2
        .Buffer(.Length + 2) = v3
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendFour
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'   v3 - see vba-regex
'   v4 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendFour(ByRef lab As ArrayBuffer, ByVal v1 As Long, ByVal v2 As Long, ByVal v3 As Long, ByVal v4 As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 4
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v1
        .Buffer(.Length + 1) = v2
        .Buffer(.Length + 2) = v3
        .Buffer(.Length + 3) = v4
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendFive
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'   v3 - see vba-regex
'   v4 - see vba-regex
'   v5 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendFive(ByRef lab As ArrayBuffer, ByVal v1 As Long, ByVal v2 As Long, ByVal v3 As Long, ByVal v4 As Long, v5 As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 5
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v1
        .Buffer(.Length + 1) = v2
        .Buffer(.Length + 2) = v3
        .Buffer(.Length + 3) = v4
        .Buffer(.Length + 4) = v5
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendEight
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'   v3 - see vba-regex
'   v4 - see vba-regex
'   v5 - see vba-regex
'   v6 - see vba-regex
'   v7 - see vba-regex
'   v8 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendEight(ByRef lab As ArrayBuffer, ByVal v1 As Long, ByVal v2 As Long, ByVal v3 As Long, ByVal v4 As Long, v5 As Long, v6 As Long, v7 As Long, v8 As Long)
    Dim requiredCapacity As Long
    With lab
        requiredCapacity = .Length + 8
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        .Buffer(.Length) = v1
        .Buffer(.Length + 1) = v2
        .Buffer(.Length + 2) = v3
        .Buffer(.Length + 3) = v4
        .Buffer(.Length + 4) = v5
        .Buffer(.Length + 5) = v6
        .Buffer(.Length + 6) = v7
        .Buffer(.Length + 7) = v8
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendFill
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   cnt - see vba-regex
'   v - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendFill(ByRef lab As ArrayBuffer, ByVal cnt As Long, ByVal v As Long)
    Dim requiredCapacity As Long, i As Long
    With lab
        requiredCapacity = .Length + cnt
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        i = .Length
        Do While i < requiredCapacity: .Buffer(i) = v: i = i + 1: Loop
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendSlice
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   offset - see vba-regex
'   Length - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendSlice(ByRef lab As ArrayBuffer, ByVal offset As Long, ByVal Length As Long)
    Dim requiredCapacity As Long, i As Long, j As Long, upper As Long
    With lab
        requiredCapacity = .Length + Length
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
        upper = offset + Length: i = offset: j = .Length
        Do While i < upper
            .Buffer(j) = .Buffer(i)
            i = i + 1: j = j + 1
        Loop
        .Length = requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendUnspecified
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   n - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendUnspecified(ByRef lab As ArrayBuffer, ByVal n As Long)
    Dim requiredCapacity As Long
    With lab
        .Length = .Length + n
        requiredCapacity = .Length
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity
    End With
End Sub

'-------------------------------------------------------
' Sub: AppendPrefixedPairsArray
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   prefix - see vba-regex
'   ary - see vba-regex
'   aryStart - see vba-regex
'   aryLength - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendPrefixedPairsArray(ByRef lab As ArrayBuffer, ByVal prefix As Long, ByRef ary() As Long, ByVal aryStart As Long, ByVal aryLength As Long)
    ' prefix, number of pairs, pairs
    Dim requiredCapacity As Long, ub As Long, i As Long, j As Long
    With lab
        i = .Length
        .Length = .Length + aryLength + 2
        requiredCapacity = .Length
        If requiredCapacity > .Capacity Then IncreaseCapacity lab, requiredCapacity

        .Buffer(i) = prefix: i = i + 1
        .Buffer(i) = aryLength \ 2: i = i + 1
        ub = aryStart + aryLength - 1
        For j = aryStart To ub
            .Buffer(i) = ary(j)
            i = i + 1
        Next
    End With
End Sub

'-------------------------------------------------------
' Sub: IncreaseCapacity
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lab - see vba-regex
'   requiredCapacity - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub IncreaseCapacity(ByRef lab As ArrayBuffer, requiredCapacity As Long)
    Dim cap As Long
    With lab
        cap = .Capacity
        If cap <= ArrayBufferConstant.ARRAY_BUFFER_MINIMUM_CAPACITY Then cap = ArrayBufferConstant.ARRAY_BUFFER_MINIMUM_CAPACITY
        Do Until cap >= requiredCapacity
            cap = cap + cap \ 2
        Loop
        ReDim Preserve .Buffer(0 To cap - 1) As Long
        .Capacity = cap
    End With
End Sub

' ---- RegexNumericConstants ----

' ---- RegexErrors ----

'-------------------------------------------------------
' Function: isCaseInsensitive
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexBytecode ----
Private Function isCaseInsensitive(ByRef bytecode() As Long) As Boolean
    isCaseInsensitive = _
        (bytecode(BYTECODE_IDX_PROPERTIES) And BYTECODE_PROPERTY_CASE_INSENSITIVE) <> 0
End Function

'-------------------------------------------------------
' Function: GetIdentifierId
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'   lake - see vba-regex
'   identifier - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetIdentifierId( _
    ByRef bytecode() As Long, _
    ByRef lake As String, _
    ByRef identifier As String _
) As Long
    Dim aa As Long, bb As Long, mm As Long, compare As Long, identifierLength As Long

    identifierLength = Len(identifier)

    aa = BYTECODE_IDENTIFIER_MAP_BEGIN
    bb = BYTECODE_IDENTIFIER_MAP_BEGIN + BYTECODE_IDENTIFIER_MAP_ENTRY_SIZE * bytecode(BYTECODE_IDX_N_IDENTIFIERS)

    ' Find numeric id for identifier name.
    ' We are doing a binary search here.
    ' Invariant: Value we are looking for, if it exists, is always contained in the interval [aa;bb).
    Do
        If aa >= bb Then GetIdentifierId = -1: Exit Function ' identifier not found

        mm = aa + 3 * ((bb - aa) \ 6)
        If identifierLength < bytecode(mm + 1) Then
            bb = mm
        ElseIf identifierLength > bytecode(mm + 1) Then
            aa = mm + 3
        Else
            compare = StrComp( _
                identifier, _
                Mid$(lake, bytecode(mm), bytecode(mm + 1)), _
                vbBinaryCompare _
            )
            If compare < 0 Then
                bb = mm
            ElseIf compare > 0 Then
                aa = mm + 3
            Else
                ' found
                GetIdentifierId = bytecode(mm + 2)
                Exit Function
            End If
        End If
    Loop

End Function

'-------------------------------------------------------
' Sub: AstTableInitialize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexAst ----
Private Sub AstTableInitialize()
    InitializeAstTable StaticData
End Sub

'-------------------------------------------------------
' Sub: InitializeAstTable
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   t - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeAstTable(ByRef t() As Long)
    Const b As Long = AST_TABLE_START
    Const blen As Long = b + AST_TABLE_OFFSET_BLEN
    Const esfs As Long = b + AST_TABLE_OFFSET_ESFS
    Const e As Long = AST_TABLE_ENTRY_LENGTH

    ' blen: length of bytecode generated for this node (meaningful only if .nc >= 0)
    ' esfs: extra stack space required when generating bytecode for this node
    '   Only nodes with children are permitted to require extra stack space.
    '   Hence .esfs > 0 must imply .nc >= 1.

    ' ! When adding new entries, make sure to adjust BYTECODE_GENERATOR_INITIAL_STACK_CAPACITY below, if necessary!
    ' ! See comment on BYTECODE_GENERATOR_INITIAL_STACK_CAPACITY below.

    t(blen + e * AST_STRING) = 2:                       t(esfs + e * AST_STRING) = 0
    t(blen + e * AST_DISJ) = 4:                         t(esfs + e * AST_DISJ) = 1
    t(blen + e * AST_CONCAT) = 0:                       t(esfs + e * AST_CONCAT) = 0
    t(blen + e * AST_CHAR) = 2:                         t(esfs + e * AST_CHAR) = 0
    t(blen + e * AST_CAPTURE) = 4:                      t(esfs + e * AST_CAPTURE) = 0
    t(blen + e * AST_REPEAT_EXACTLY) = 7:               t(esfs + e * AST_REPEAT_EXACTLY) = 2
    t(blen + e * AST_REPEAT_EXACTLY_POSSESSIVE) = 9:    t(esfs + e * AST_REPEAT_EXACTLY_POSSESSIVE) = 1
    t(blen + e * AST_PERIOD) = 1:                       t(esfs + e * AST_PERIOD) = 0
    t(blen + e * AST_ASSERT_START) = 1:                 t(esfs + e * AST_ASSERT_START) = 0
    t(blen + e * AST_ASSERT_END) = 1:                   t(esfs + e * AST_ASSERT_END) = 0
    t(blen + e * AST_ASSERT_WORD_BOUNDARY) = 1:         t(esfs + e * AST_ASSERT_WORD_BOUNDARY) = 0
    t(blen + e * AST_ASSERT_NOT_WORD_BOUNDARY) = 1:     t(esfs + e * AST_ASSERT_NOT_WORD_BOUNDARY) = 0
    t(blen + e * AST_MATCH) = 1:                        t(esfs + e * AST_MATCH) = 0
    t(blen + e * AST_ZEROONE_GREEDY) = 2:               t(esfs + e * AST_ZEROONE_GREEDY) = 1
    t(blen + e * AST_ZEROONE_HUMBLE) = 2:               t(esfs + e * AST_ZEROONE_HUMBLE) = 1
    t(blen + e * AST_ZEROONE_POSSESSIVE) = 3:           t(esfs + e * AST_ZEROONE_POSSESSIVE) = 1
    t(blen + e * AST_STAR_GREEDY) = 4:                  t(esfs + e * AST_STAR_GREEDY) = 1
    t(blen + e * AST_STAR_HUMBLE) = 4:                  t(esfs + e * AST_STAR_HUMBLE) = 1
    t(blen + e * AST_STAR_POSSESSIVE) = 5:              t(esfs + e * AST_STAR_POSSESSIVE) = 1
    t(blen + e * AST_REPEAT_MAX_GREEDY) = 7:            t(esfs + e * AST_REPEAT_MAX_GREEDY) = 2
    t(blen + e * AST_REPEAT_MAX_HUMBLE) = 7:            t(esfs + e * AST_REPEAT_MAX_HUMBLE) = 2
    t(blen + e * AST_REPEAT_MAX_POSSESSIVE) = 8:        t(esfs + e * AST_REPEAT_MAX_POSSESSIVE) = 1
    t(blen + e * AST_RANGES) = 2:                       t(esfs + e * AST_RANGES) = 0
    t(blen + e * AST_INVRANGES) = 2:                    t(esfs + e * AST_INVRANGES) = 0
    t(blen + e * AST_ASSERT_POS_LOOKAHEAD) = 4:         t(esfs + e * AST_ASSERT_POS_LOOKAHEAD) = 2
    t(blen + e * AST_ASSERT_NEG_LOOKAHEAD) = 4:         t(esfs + e * AST_ASSERT_NEG_LOOKAHEAD) = 2
    t(blen + e * AST_ASSERT_POS_LOOKBEHIND) = 4:        t(esfs + e * AST_ASSERT_POS_LOOKBEHIND) = 2
    t(blen + e * AST_ASSERT_NEG_LOOKBEHIND) = 4:        t(esfs + e * AST_ASSERT_NEG_LOOKBEHIND) = 2
    t(blen + e * AST_FAIL) = 1:                         t(esfs + e * AST_FAIL) = 0
    t(blen + e * AST_BACKREFERENCE) = 2:                t(esfs + e * AST_BACKREFERENCE) = 0
    t(blen + e * AST_NAMED) = 3:                        t(esfs + e * AST_NAMED) = 0
    t(blen + e * AST_MODIFIER_SCOPE) = 0:               t(esfs + e * AST_MODIFIER_SCOPE) = 1
    t(blen + e * AST_EMPTY) = 0:                        t(esfs + e * AST_EMPTY) = 0
    t(blen + e * AST_CHAR_CONCAT) = 2:                  t(esfs + e * AST_CHAR_CONCAT) = 0
    t(blen + e * AST_STRING_CONCAT) = 2:                t(esfs + e * AST_STRING_CONCAT) = 0
    t(blen + e * AST_ACTUAL) = 0:                       t(esfs + e * AST_ACTUAL) = 0
    t(blen + e * AST_PLUS_GREEDY) = 3:                  t(esfs + e * AST_PLUS_GREEDY) = 1
    t(blen + e * AST_PLUS_HUMBLE) = 3:                  t(esfs + e * AST_PLUS_HUMBLE) = 1
End Sub

'-------------------------------------------------------
' Sub: AstToBytecode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ast - see vba-regex
'   identifierTree - see vba-regex
'   caseInsensitive - see vba-regex
'   bytecode - see vba-regex
'   maxExpansion - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' A zero expansion budget retains the compact counted instructions. Otherwise
' the sizing traversal also chooses bounded, consuming repeats to expand.
Private Sub AstToBytecode( _
    ByRef ast As ArrayBuffer, _
    ByRef identifierTree As IdentifierTreeTy, _
    ByVal caseInsensitive As Boolean, ByRef bytecode() As Long, _
    Optional ByVal maxExpansion As Long = DEFAULT_QUANTIFIER_EXPANSION_LIMIT _
)
    Dim bytecodePtr As Long, startAfterCaptures As Long
    Dim curNode As Long, prevNode As Long
    Dim stack() As Long, sp As Long, nodePlan() As Long
    Dim direction As Long ' 0 = left before right, -1 = right before left
    Dim returningFromFirstChild As Long ' 0 = no, RegexNumericConstants.LONG_FIRST_BIT = yes
    Dim modifiers As Long, actualRoot As Long
    Dim requiresDfsMatching As Boolean
    Dim dfaBwRun As Boolean, singlePath As Boolean, expandRepeats As Boolean

    ' temporaries, do not survive over more than one iteration
    Dim opcode1 As Long, opcode2 As Long, opcode3 As Long, tmp As Long, tmpCnt As Long, _
        e As Long, j As Long, patchPos As Long, maxSave As Long

    If Not astTableInitialized Then AstTableInitialize

    ' amend AST
    tmp = ast.Length
    actualRoot = ast.Buffer(0)
    AppendTwo ast, AST_ACTUAL, actualRoot

    AppendLong ast, AST_PERIOD
    AppendThree ast, AST_MODIFIER_SCOPE, tmp + 2, MODIFIER_S_MASK
    AppendTwo ast, AST_STAR_HUMBLE, tmp + 3
    AppendThree ast, AST_CONCAT, tmp + 6, tmp
    ast.Buffer(0) = tmp + 8

    PrepareStackAndBytecodeBuffer ast, identifierTree, caseInsensitive, _
        requiresDfsMatching, stack, bytecode, nodePlan, maxExpansion, expandRepeats

    modifiers = caseInsensitive And MODIFIER_I_MASK

    curNode = ast.Buffer(0) ' first word contains index of root
    bytecodePtr = BYTECODE_FIXED_PROLOGUE_LAST_IDX + 3 * bytecode(1) + 1
    bytecode(BYTECODE_IDX_START_WITH_PREFIX) = bytecodePtr
    maxSave = -1
    direction = 0

    dfaBwRun = False

StartBytecodeGeneration:
    sp = 0
    prevNode = -1
    returningFromFirstChild = 0

ContinueLoop:
    ' The following statement depends on the numerical values of our constants!
    ' The following comment line serves as a marker enabling us to locate this line of
    ' code by doing a find:
    ' __AST_NUMERICAL_VALUES__
    On ast.Buffer(curNode + NODE_TYPE) GoTo _
        L_STRING, L_DISJ, L_CONCAT, L_CHAR, L_CAPTURE, _
        L_REPEAT_EXACTLY, HandleRepeatExactlyPossessive, L_PERIOD, L_ASSERT_START, _
            L_ASSERT_END, _
        L_ASSERT_WORD_BOUNDARY, L_ASSERT_NOT_WORD_BOUNDARY, L_MATCH, _
            L_ZEROONE_GREEDY, L_ZEROONE_HUMBLE, _
        HandleZeroonePossessive, L_STAR_GREEDY, L_STAR_HUMBLE, HandleStarPossessive, _
            L_REPEAT_MAX_GREEDY, _
        L_REPEAT_MAX_HUMBLE, HandleRepeatQuantifiedPossessive, L_RANGES, L_INVRANGES, _
            L_ASSERT_POS_LOOKAHEAD, _
        L_ASSERT_NEG_LOOKAHEAD, L_ASSERT_POS_LOOKBEHIND, L_ASSERT_NEG_LOOKBEHIND, _
            L_FAIL, L_BACKREFERENCE, _
        L_NAMED, L_MODIFIER_SCOPE, TurnToParent, L_CHAR_CONCAT, L_STRING_CONCAT, _
        L_ACTUAL, L_PLUS, L_PLUS

    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR ' unreachable

L_STRING:
    tmpCnt = ast.Buffer(curNode + 1) ' assert(tmpCnt >= 1)
    j = curNode + 2 + ((tmpCnt - 1) And direction)
    e = curNode + 1 + tmpCnt - ((tmpCnt - 1) And direction)
    tmp = 1 + 2 * direction

    bytecode(bytecodePtr) = REOP_STRING Or modifiers And MODIFIER_I_ACTIVE
    bytecodePtr = bytecodePtr + 1
    bytecode(bytecodePtr) = tmpCnt
    bytecodePtr = bytecodePtr + 1
    Do
        bytecode(bytecodePtr) = ast.Buffer(j)
        bytecodePtr = bytecodePtr + 1
        If j = e Then Exit Do
        j = j + tmp
    Loop
    GoTo TurnToParent
L_STRING_CONCAT:
    If (returningFromFirstChild <> 0) Xor direction Then
        tmpCnt = ast.Buffer(curNode + 2) ' assert(tmpCnt >= 1)
        j = curNode + 3 + ((tmpCnt - 1) And direction)
        e = curNode + 2 + tmpCnt - ((tmpCnt - 1) And direction)
        tmp = 1 + 2 * direction

        bytecode(bytecodePtr) = REOP_STRING Or modifiers And MODIFIER_I_ACTIVE
        bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt
        bytecodePtr = bytecodePtr + 1
        Do
            bytecode(bytecodePtr) = ast.Buffer(j)
            bytecodePtr = bytecodePtr + 1
            If j = e Then Exit Do
            j = j + tmp
        Loop
    End If
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else ' previous was parent
        GoTo TurnToLeftChild
    End If
L_RANGES:
    opcode1 = REOP_RANGES Or modifiers And MODIFIER_I_ACTIVE
    GoTo HandleRanges
L_INVRANGES:
    opcode1 = REOP_INVRANGES Or modifiers And MODIFIER_I_ACTIVE
    GoTo HandleRanges
L_CHAR:
    bytecode(bytecodePtr) = REOP_CHAR Or modifiers And MODIFIER_I_ACTIVE
    bytecodePtr = bytecodePtr + 1
    bytecode(bytecodePtr) = ast.Buffer(curNode + 1)
    bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_CHAR_CONCAT:
    If (returningFromFirstChild <> 0) Xor direction Then
        bytecode(bytecodePtr) = REOP_CHAR Or modifiers And MODIFIER_I_ACTIVE
        bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = ast.Buffer(curNode + 2)
        bytecodePtr = bytecodePtr + 1
    End If
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else ' previous was parent
        GoTo TurnToLeftChild
    End If
L_PERIOD:
    bytecode(bytecodePtr) = REOP_DOT Or modifiers And MODIFIER_S_MASK
    bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_MATCH:
    bytecode(bytecodePtr) = REOP_MATCH: bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_ASSERT_START:
    bytecode(bytecodePtr) = REOP_ASSERT_START Or modifiers And MODIFIER_M_MASK
    bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_ASSERT_END:
    bytecode(bytecodePtr) = REOP_ASSERT_END Or modifiers And MODIFIER_M_MASK
    bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_ASSERT_WORD_BOUNDARY:
    bytecode(bytecodePtr) = REOP_ASSERT_WORD_BOUNDARY: bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_ASSERT_NOT_WORD_BOUNDARY:
    bytecode(bytecodePtr) = REOP_ASSERT_NOT_WORD_BOUNDARY: bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_DISJ:
    singlePath = False
    If returningFromFirstChild Then ' previous was left child
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = REOP_JUMP: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = bytecodePtr - patchPos - 1

        GoTo TurnToRightChild
    ElseIf prevNode = ast.Buffer(curNode + NODE_RCHILD) Then ' previous was right child
        sp = sp - 1: patchPos = stack(sp)
        bytecode(patchPos) = bytecodePtr - patchPos - 1

        GoTo TurnToParent
    Else ' previous was parent
        bytecode(bytecodePtr) = REOP_SPLIT1: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If
L_CONCAT:
    If returningFromFirstChild Then ' previous was first child
        GoTo TurnToSecondChild
    ElseIf prevNode = ast.Buffer(curNode + NODE_RCHILD + direction) Then ' previous was second child
        GoTo TurnToParent
    Else ' previous was parent
        GoTo TurnToFirstChild
    End If
L_CAPTURE:
    If returningFromFirstChild Then
        If dfaBwRun Then GoTo TurnToParent
        If startAfterCaptures = bytecodePtr Then startAfterCaptures = bytecodePtr + 2
        bytecode(bytecodePtr) = REOP_SAVE: bytecodePtr = bytecodePtr + 1
        tmp = ast.Buffer(curNode + 2) * 2 + 1
        If tmp > maxSave Then maxSave = tmp
        bytecode(bytecodePtr) = tmp + direction: bytecodePtr = bytecodePtr + 1
        GoTo TurnToParent
    Else
        If dfaBwRun Then GoTo TurnToLeftChild
        If startAfterCaptures = bytecodePtr Then startAfterCaptures = bytecodePtr + 2
        bytecode(bytecodePtr) = REOP_SAVE: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = ast.Buffer(curNode + 2) * 2 - direction: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If
L_REPEAT_EXACTLY:
    opcode1 = REOP_REPEAT_EXACTLY_INIT: opcode2 = REOP_REPEAT_EXACTLY_START: opcode3 = REOP_REPEAT_EXACTLY_END
    GoTo HandleRepeatQuantified
L_REPEAT_MAX_GREEDY:
    opcode1 = REOP_REPEAT_MAX_GREEDY_INIT: opcode2 = REOP_REPEAT_MAX_GREEDY_START: opcode3 = REOP_REPEAT_MAX_GREEDY_END
    GoTo HandleRepeatQuantified
L_REPEAT_MAX_HUMBLE:
    opcode1 = REOP_REPEAT_MAX_HUMBLE_INIT: opcode2 = REOP_REPEAT_MAX_HUMBLE_START: opcode3 = REOP_REPEAT_MAX_HUMBLE_END
    GoTo HandleRepeatQuantified
L_ZEROONE_GREEDY:
    opcode1 = REOP_SPLIT1
    GoTo HandleZeroone
L_ZEROONE_HUMBLE:
    opcode1 = REOP_SPLIT2
    GoTo HandleZeroone
L_STAR_GREEDY:
    opcode1 = REOP_SPLIT1
    GoTo HandleStar
L_STAR_HUMBLE:
    opcode1 = REOP_SPLIT2
    GoTo HandleStar
L_ASSERT_POS_LOOKAHEAD:
    opcode1 = REOP_LOOKPOS: opcode2 = REOP_END_LOOKPOS
    GoTo HandleLookahead
L_ASSERT_NEG_LOOKAHEAD:
    opcode1 = REOP_LOOKNEG: opcode2 = REOP_END_LOOKNEG
    GoTo HandleLookahead
L_ASSERT_POS_LOOKBEHIND:
    opcode1 = REOP_LOOKPOS: opcode2 = REOP_END_LOOKPOS
    GoTo HandleLookbehind
L_ASSERT_NEG_LOOKBEHIND:
    opcode1 = REOP_LOOKNEG: opcode2 = REOP_END_LOOKNEG
    GoTo HandleLookbehind
L_FAIL:
    bytecode(bytecodePtr) = REOP_FAIL: bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_BACKREFERENCE:
    bytecode(bytecodePtr) = REOP_BACKREFERENCE Or modifiers And MODIFIER_I_ACTIVE
    bytecodePtr = bytecodePtr + 1
    bytecode(bytecodePtr) = ast.Buffer(curNode + 1): bytecodePtr = bytecodePtr + 1
    GoTo TurnToParent
L_NAMED:
    If returningFromFirstChild Then
        ' nothing to be done
        GoTo TurnToParent
    Else
        If dfaBwRun Then GoTo TurnToLeftChild
        If startAfterCaptures = bytecodePtr Then startAfterCaptures = bytecodePtr + 3
        bytecode(bytecodePtr) = REOP_SET_NAMED: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = ast.Buffer(curNode + 2): bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = ast.Buffer(curNode + 3): bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If
L_MODIFIER_SCOPE:
    If returningFromFirstChild Then
        sp = sp - 1: modifiers = stack(sp)
        GoTo TurnToParent
    Else
        stack(sp) = modifiers: sp = sp + 1
        tmp = ast.Buffer(curNode + 2)
        modifiers = MODIFIER_WRITE_MASK And (modifiers Or tmp) Or _
            MODIFIER_ACTIVE_MASK And ( _
                modifiers Xor tmp * 2 And (tmp Xor modifiers) _
            )
        GoTo TurnToLeftChild
    End If
L_ACTUAL:
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else
        singlePath = True ' exclude the implicit unanchored search loop
        bytecode(BYTECODE_IDX_START_ACTUAL) = bytecodePtr
        ' Advance this local past leading captures, until another instruction is emitted.
        startAfterCaptures = bytecodePtr
        GoTo TurnToLeftChild
    End If

HandleRanges: ' requires: opcode1
    tmpCnt = ast.Buffer(curNode + 1)
    bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
    j = curNode
    e = curNode + 1 + 2 * tmpCnt
    Do ' copy everything, including first word, which is the length
        j = j + 1
        bytecode(bytecodePtr) = ast.Buffer(j): bytecodePtr = bytecodePtr + 1
    Loop Until j = e
    GoTo TurnToParent

HandleRepeatQuantified: ' requires: opcode1, opcode2, opcode 3
    If ast.Buffer(curNode) <> AST_REPEAT_EXACTLY Then singlePath = False
    If expandRepeats Then
        If nodePlan(curNode) And NODE_UNROLL Then GoTo UnrollRepeat
    End If
    tmpCnt = ast.Buffer(curNode + 2)
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = opcode3: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        tmp = bytecodePtr - patchPos
        bytecode(bytecodePtr) = tmp: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = tmp
        GoTo TurnToParent
    Else
        bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = opcode2: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

UnrollRepeat:
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        If nodePlan(curNode) And NODE_LITERAL Then
            opcode1 = bytecode(patchPos)
            If (opcode1 And REOP_OPCODE_MASK) = REOP_CHAR Then
                bytecode(patchPos + 2) = bytecode(patchPos + 1)
                bytecodePtr = bytecodePtr + 1
            End If
            tmp = bytecodePtr - patchPos - 2
            bytecode(patchPos) = REOP_STRING Or (opcode1 And Not REOP_OPCODE_MASK)
            bytecode(patchPos + 1) = tmp * ast.Buffer(curNode + 2)
            patchPos = patchPos + 2 ' copy literal data, retaining one header
        End If
        tmp = bytecodePtr - patchPos
        e = bytecodePtr
        ' All control-flow offsets in the body are relative. Copy the block in
        ' its emitted direction, retaining capture slots and branch priority.
        For tmpCnt = 2 To ast.Buffer(curNode + 2)
            For j = patchPos To e - 1
                bytecode(bytecodePtr) = bytecode(j): bytecodePtr = bytecodePtr + 1
            Next
        Next
        If ast.Buffer(curNode) <> AST_REPEAT_EXACTLY Then
            ' Nested optionals: every split exits the entire remaining chain.
            For j = patchPos + 1 To bytecodePtr - 1 Step tmp
                bytecode(j) = bytecodePtr - j - 1
            Next
        End If
        GoTo TurnToParent
    Else
        stack(sp) = bytecodePtr: sp = sp + 1
        If ast.Buffer(curNode) <> AST_REPEAT_EXACTLY Then
            If ast.Buffer(curNode) = AST_REPEAT_MAX_HUMBLE Then tmp = REOP_SPLIT2 Else tmp = REOP_SPLIT1
            bytecode(bytecodePtr) = tmp: bytecodePtr = bytecodePtr + 2
        End If
        GoTo TurnToLeftChild
    End If

HandleRepeatQuantifiedPossessive:
    tmpCnt = ast.Buffer(curNode + 2)
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = REOP_COMMIT_POSSESSIVE: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = REOP_REPEAT_MAX_GREEDY_END: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        tmp = bytecodePtr - patchPos
        bytecode(bytecodePtr) = tmp: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = tmp
        GoTo TurnToParent
    Else
        requiresDfsMatching = True
        bytecode(bytecodePtr) = REOP_REPEAT_MAX_GREEDY_INIT: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = REOP_REPEAT_MAX_GREEDY_START Or REOP_FLAG_POSSESSIVE: _
            bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

HandleRepeatExactlyPossessive:
    tmpCnt = ast.Buffer(curNode + 2)
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = REOP_COMMIT_POSSESSIVE: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = REOP_REPEAT_EXACTLY_END: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        tmp = bytecodePtr - patchPos
        bytecode(bytecodePtr) = tmp: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = tmp
        GoTo TurnToParent
    Else
        requiresDfsMatching = True
        bytecode(bytecodePtr) = REOP_REPEAT_EXACTLY_INIT: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = REOP_REPEAT_EXACTLY_START Or REOP_FLAG_POSSESSIVE: _
            bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = tmpCnt: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = REOP_FAIL: _
            bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

HandleZeroone: ' requires: opcode1
    singlePath = False
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(patchPos) = bytecodePtr - patchPos - 1
        GoTo TurnToParent
    Else
        bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

HandleZeroonePossessive:
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = REOP_COMMIT_POSSESSIVE: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = bytecodePtr - patchPos - 1
        GoTo TurnToParent
    Else
        requiresDfsMatching = True
        bytecode(bytecodePtr) = REOP_SPLIT1 Or REOP_FLAG_POSSESSIVE: _
            bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

L_PLUS:
    singlePath = False
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        If ast.Buffer(curNode) = AST_PLUS_GREEDY Then tmp = REOP_LOOP_GREEDY Else tmp = REOP_LOOP_HUMBLE
        bytecode(bytecodePtr) = tmp
        bytecode(bytecodePtr + 1) = patchPos - bytecodePtr - 2
        bytecodePtr = bytecodePtr + 2
        GoTo TurnToParent
    Else
        ' Besides distinguishing initial entry, the marker keeps DFS progress
        ' landmarks distinct when a plus begins with another plus.
        bytecode(bytecodePtr) = REOP_LOOP_INIT: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1
        GoTo TurnToLeftChild
    End If

HandleStar:
    singlePath = False
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        tmp = bytecodePtr - patchPos + 1
        If nodePlan(ast.Buffer(curNode + 1)) And NODE_NULLABLE Then
            ' Separate initial entry from repetition: (body+)? with one body.
            ' The post-body split saves the continuation with this iteration's
            ' captures before attempting another visit to the body.
            If ast.Buffer(curNode) = AST_STAR_GREEDY Then
                bytecode(bytecodePtr) = REOP_LOOP_GREEDY
            Else
                bytecode(bytecodePtr) = REOP_LOOP_HUMBLE
            End If
            bytecode(bytecodePtr + 1) = -tmp
        Else
            bytecode(bytecodePtr) = REOP_JUMP
            bytecode(bytecodePtr + 1) = -(tmp + 2)
        End If
        bytecodePtr = bytecodePtr + 2
        bytecode(patchPos) = tmp
        GoTo TurnToParent
    Else
        bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

HandleStarPossessive:
    If returningFromFirstChild Then
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = REOP_COMMIT_POSSESSIVE: bytecodePtr = bytecodePtr + 1
        tmp = bytecodePtr - patchPos + 1
        bytecode(bytecodePtr) = REOP_JUMP: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = -(tmp + 2): bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = tmp
        GoTo TurnToParent
    Else
        requiresDfsMatching = True
        bytecode(bytecodePtr) = REOP_SPLIT1 Or REOP_FLAG_POSSESSIVE: _
            bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        GoTo TurnToLeftChild
    End If

HandleLookahead: ' requires opcode1, opcode2
    If returningFromFirstChild Then
        sp = sp - 1: direction = stack(sp)
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = opcode2: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = bytecodePtr - patchPos - 1
        GoTo TurnToParent
    Else
        bytecode(bytecodePtr) = REOP_CHECK_LOOKAHEAD: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        stack(sp) = direction: sp = sp + 1
        direction = 0
        GoTo TurnToLeftChild
    End If

HandleLookbehind: ' requires opcode1, opcode2
    If returningFromFirstChild Then
        sp = sp - 1: direction = stack(sp)
        sp = sp - 1: patchPos = stack(sp)
        bytecode(bytecodePtr) = opcode2: bytecodePtr = bytecodePtr + 1
        bytecode(patchPos) = bytecodePtr - patchPos - 1
        GoTo TurnToParent
    Else
        bytecode(bytecodePtr) = REOP_CHECK_LOOKBEHIND: bytecodePtr = bytecodePtr + 1
        bytecode(bytecodePtr) = opcode1: bytecodePtr = bytecodePtr + 1
        stack(sp) = bytecodePtr: sp = sp + 1: bytecodePtr = bytecodePtr + 1
        stack(sp) = direction: sp = sp + 1
        direction = -1
        GoTo TurnToLeftChild
    End If

TurnToParent:
    prevNode = curNode
    If sp = 0 Then GoTo BreakLoop
    sp = sp - 1: tmp = stack(sp)
    curNode = tmp And LONG_ALL_BUT_FIRST_BIT
    returningFromFirstChild = tmp And LONG_FIRST_BIT
    GoTo ContinueLoop
TurnToLeftChild:
    prevNode = curNode
    stack(sp) = curNode Or LONG_FIRST_BIT: sp = sp + 1
    curNode = ast.Buffer(curNode + NODE_LCHILD)
    returningFromFirstChild = 0
    GoTo ContinueLoop
TurnToRightChild:
    prevNode = curNode
    stack(sp) = curNode: sp = sp + 1
    curNode = ast.Buffer(curNode + NODE_RCHILD)
    returningFromFirstChild = 0
    GoTo ContinueLoop
TurnToFirstChild:
    prevNode = curNode
    stack(sp) = curNode Or LONG_FIRST_BIT: sp = sp + 1
    curNode = ast.Buffer(curNode + NODE_LCHILD - direction)
    returningFromFirstChild = 0
    GoTo ContinueLoop
TurnToSecondChild:
    prevNode = curNode
    stack(sp) = curNode: sp = sp + 1
    curNode = ast.Buffer(curNode + NODE_RCHILD + direction)
    returningFromFirstChild = 0
    GoTo ContinueLoop

BreakLoop:
    If dfaBwRun Then
        bytecode(bytecodePtr) = REOP_MATCH
    Else
        bytecode(BYTECODE_IDX_MAX_PROPER_CAPTURE_SLOT) = maxSave
        bytecode(bytecodePtr) = REOP_MATCH: bytecodePtr = bytecodePtr + 1
        bytecode(BYTECODE_IDX_PROPERTIES) = _
            bytecode(BYTECODE_IDX_PROPERTIES) Or _
            (BYTECODE_PROPERTY_REQUIRES_DFS_MATCHING And _
                requiresDfsMatching)
        If Not requiresDfsMatching Then
            dfaBwRun = True
            curNode = actualRoot
            direction = -1
            bytecode(BYTECODE_IDX_START_DFA_BW_RUN) = bytecodePtr
            GoTo StartBytecodeGeneration
        End If
        bytecode(BYTECODE_IDX_START_DFA_BW_RUN) = -1
    End If

    bytecode(BYTECODE_IDX_START_AFTER_CAPTURES) = startAfterCaptures

    If Not requiresDfsMatching And singlePath Then
        If LeadingStartAnchor(bytecode) <> 0 Then
            If Not IsLiteralBytecode(bytecode) Then _
                bytecode(BYTECODE_IDX_PROPERTIES) = bytecode(BYTECODE_IDX_PROPERTIES) Or BYTECODE_PROPERTY_PREFER_DFS
        End If
    End If
End Sub

'-------------------------------------------------------
' Sub: PrepareStackAndBytecodeBuffer
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ast - see vba-regex
'   identifierTree - see vba-regex
'   caseInsensitive - see vba-regex
'   requiresDfsMatching - see vba-regex
'   stack - see vba-regex
'   bytecode - see vba-regex
'   nodePlan - see vba-regex
'   maxExpansion - see vba-regex
'   expandRepeats - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' This traversal reserves at least the stack space used by bytecode generation;
' ordinary repeats also reserve two sizing checkpoints for their child.
' This means we can abstain from checking stack capacities later.
Private Sub PrepareStackAndBytecodeBuffer( _
    ByRef ast As ArrayBuffer, _
    ByRef identifierTree As IdentifierTreeTy, _
    ByVal caseInsensitive As Boolean, _
    ByRef requiresDfsMatching As Boolean, _
    ByRef stack() As Long, _
    ByRef bytecode() As Long, ByRef nodePlan() As Long, ByVal maxExpansion As Long, _
    ByRef expandRepeats As Boolean _
)
    Dim sp As Long, prevNode As Long, curNode As Long, esfs As Long, stackCapacity As Long
    Dim tmp As Long, astTableIdx As Long, leftNode As Long, rightNode As Long, bodyNode As Long
    Dim bytecodeLength As Long, saveBytecodeLength As Long
    Dim extraLength As Long, extraSaves As Long, bodyLength As Long, splitLength As Long, expandedLength As Long
    Dim expandedRequiresDfs As Boolean, canExpand As Boolean, originalTotal As Double, expandedTotal As Double
    Dim returningFromFirstChild As Long ' 0 = no, RegexNumericConstants.LONG_FIRST_BIT = yes

    ' The initial stack capacity must be >= 2 * max([1 + entry.esfs for entry in AST_TABLE]),
    '   since when increasing the stack capacity, we increase by (current size \ 2) and
    '   we assume that this will be sufficient for the next stack frame.
    Const BYTECODE_GENERATOR_INITIAL_STACK_CAPACITY As Long = 8

    stackCapacity = BYTECODE_GENERATOR_INITIAL_STACK_CAPACITY
    ReDim stack(0 To BYTECODE_GENERATOR_INITIAL_STACK_CAPACITY - 1) As Long
    ReDim nodePlan(0 To ast.Length - 1) As Long
    canExpand = maxExpansion > 0

    sp = 0

    prevNode = -1
    curNode = ast.Buffer(0) ' first word contains index of root
    returningFromFirstChild = 0

    bytecodeLength = 0
    requiresDfsMatching = False
    NullableLoopSeen = False ' Tools_RegexEngine
    saveBytecodeLength = 0

ContinueLoop:
    ' The parser represents A+ as a shared-body concatenation A A*. Normalize
    ' that representation here, after AST construction and within this existing
    ' traversal. For A{n,}, retain n-1 mandatory copies followed by A+.
    If ast.Buffer(curNode) = AST_CONCAT Then
        leftNode = ast.Buffer(curNode + 1): rightNode = ast.Buffer(curNode + 2)
        tmp = ast.Buffer(rightNode)
        If tmp = AST_STAR_GREEDY Or tmp = AST_STAR_HUMBLE Then
            bodyNode = ast.Buffer(rightNode + 1)
            If leftNode = bodyNode Then
                ast.Buffer(curNode) = AST_PLUS_GREEDY - (tmp = AST_STAR_HUMBLE)
            ElseIf ast.Buffer(leftNode) = AST_REPEAT_EXACTLY Then
                If ast.Buffer(leftNode + 1) = bodyNode Then
                    ast.Buffer(leftNode + 2) = ast.Buffer(leftNode + 2) - 1
                    ast.Buffer(rightNode) = AST_PLUS_GREEDY - (tmp = AST_STAR_HUMBLE)
                End If
            End If
        End If
    End If
    astTableIdx = ast.Buffer(curNode + NODE_TYPE) * AST_TABLE_ENTRY_LENGTH
    esfs = StaticData(AST_TABLE_START + astTableIdx + AST_TABLE_OFFSET_ESFS)

    On ast.Buffer(curNode + NODE_TYPE) GoTo _
        L_STRING, L_DISJ, L_CONCAT, L_CHAR, L_CAPTURE, _
        L_REPEAT_EXACTLY, L_REPEAT_EXACTLY_POSSESSIVE, L_PERIOD, L_ASSERT_START, _
            L_ASSERT_END, _
        L_ASSERT_WORD_BOUNDARY, L_ASSERT_NOT_WORD_BOUNDARY, L_MATCH, _
            L_ZEROONE_GREEDY, L_ZEROONE_HUMBLE, _
        L_ZEROONE_POSSESSIVE, L_STAR_GREEDY, L_STAR_HUMBLE, L_STAR_POSSESSIVE, _
            L_REPEAT_MAX_GREEDY, _
        L_REPEAT_MAX_HUMBLE, L_REPEAT_QUANTIFIED_POSSESSIVE, L_RANGES, L_INVRANGES, _
            L_ASSERT_POS_LOOKAHEAD, _
        L_ASSERT_NEG_LOOKAHEAD, L_ASSERT_POS_LOOKBEHIND, L_ASSERT_NEG_LOOKBEHIND, _
            L_FAIL, L_BACKREFERENCE, _
        L_NAMED, L_MODIFIER_SCOPE, L_EMPTY, L_CHAR_CONCAT, L_STRING_CONCAT, _
        L_ACTUAL, L_PLUS, L_PLUS

    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR ' unreachable

L_NAMED:
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else
        bytecodeLength = bytecodeLength + 3
        saveBytecodeLength = saveBytecodeLength + 3
        GoTo TurnToLeftChild
    End If

L_CAPTURE:
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else
        bytecodeLength = bytecodeLength + 4
        saveBytecodeLength = saveBytecodeLength + 4
        GoTo TurnToLeftChild
    End If

L_ASSERT_START:
L_ASSERT_END:
L_ASSERT_WORD_BOUNDARY:
L_ASSERT_NOT_WORD_BOUNDARY:
    bytecodeLength = bytecodeLength + 1
    GoTo TurnToParent

L_STRING_CONCAT:
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else
        bytecodeLength = bytecodeLength + 2 + ast.Buffer(curNode + 2)
        GoTo TurnToLeftChild
    End If

L_STRING:
    bytecodeLength = bytecodeLength + 2 + ast.Buffer(curNode + 1)
    GoTo TurnToParent

L_RANGES:
L_INVRANGES:
    bytecodeLength = bytecodeLength + 2 + 2 * ast.Buffer(curNode + 1)
    GoTo TurnToParent

L_BACKREFERENCE:
    requiresDfsMatching = True
    expandedRequiresDfs = True
    ' fallthrough

L_CHAR:
L_PERIOD:
L_MATCH:
L_FAIL:
L_EMPTY:
    bytecodeLength = bytecodeLength + StaticData(AST_TABLE_START + astTableIdx + AST_TABLE_OFFSET_BLEN)
    GoTo TurnToParent

L_REPEAT_EXACTLY_POSSESSIVE:
L_ZEROONE_POSSESSIVE:
L_STAR_POSSESSIVE:
L_REPEAT_QUANTIFIED_POSSESSIVE:
L_ASSERT_POS_LOOKAHEAD:
L_ASSERT_NEG_LOOKAHEAD:
L_ASSERT_POS_LOOKBEHIND:
L_ASSERT_NEG_LOOKBEHIND:
    requiresDfsMatching = True
    expandedRequiresDfs = True
    ' fallthrough

L_ZEROONE_GREEDY:
L_ZEROONE_HUMBLE:
L_STAR_GREEDY:
L_STAR_HUMBLE:
L_MODIFIER_SCOPE:
L_CHAR_CONCAT:
L_PLUS:
L_ACTUAL:
    If returningFromFirstChild Then
        GoTo TurnToParent
    Else
        bytecodeLength = bytecodeLength + StaticData(AST_TABLE_START + astTableIdx + AST_TABLE_OFFSET_BLEN)
        GoTo TurnToLeftChild
    End If

L_REPEAT_EXACTLY:
L_REPEAT_MAX_GREEDY:
L_REPEAT_MAX_HUMBLE:
    requiresDfsMatching = True
    If returningFromFirstChild Then
        If canExpand And (nodePlan(ast.Buffer(curNode + 1)) And (NODE_NONEMPTY Or NODE_UNSAFE_REPEAT)) = NODE_NONEMPTY Then
            bodyLength = bytecodeLength + extraLength - stack(sp - 2)
            splitLength = 0
            If ast.Buffer(curNode) <> AST_REPEAT_EXACTLY Then splitLength = 2
            tmp = bodyLength + splitLength
            expandedLength = 0
            If ast.Buffer(curNode) = AST_REPEAT_EXACTLY And (nodePlan(ast.Buffer(curNode + 1)) And NODE_LITERAL) <> 0 Then
                expandedLength = 2 ' one STRING header, followed by repeated data
                tmp = bodyLength - 2
                If bodyLength = 2 Then tmp = 1 ' CHAR
            End If
            ' Bound before multiplying, including already expanded children.
            If tmp <= maxExpansion - expandedLength Then
                If ast.Buffer(curNode + 2) <= (maxExpansion - expandedLength) \ tmp Then
                    nodePlan(curNode) = nodePlan(curNode) Or NODE_UNROLL
                    If expandedLength = 2 Then nodePlan(curNode) = nodePlan(curNode) Or NODE_LITERAL
                    expandedLength = expandedLength + ast.Buffer(curNode + 2) * tmp
                    tmp = ast.Buffer(curNode + 2) - 1
                    extraLength = extraLength + expandedLength - bodyLength - 7
                    extraSaves = extraSaves + tmp * (saveBytecodeLength + extraSaves - stack(sp - 1))
                    If extraLength > maxExpansion Then canExpand = False
                    GoTo TurnToParent
                End If
            End If
        End If
        expandedRequiresDfs = True
        GoTo TurnToParent
    Else
        bytecodeLength = bytecodeLength + 7
        GoTo TurnToLeftChild
    End If

L_DISJ:
L_CONCAT:
    If returningFromFirstChild Then ' previous was left child
        GoTo TurnToRightChild
    ElseIf prevNode = ast.Buffer(curNode + NODE_RCHILD) Then ' previous was right child
        GoTo TurnToParent
    Else ' previous was parent
        bytecodeLength = bytecodeLength + StaticData(AST_TABLE_START + astTableIdx + AST_TABLE_OFFSET_BLEN)
        GoTo TurnToLeftChild
    End If

    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR ' unreachable

TurnToParent:
    ' Record subtree properties while returning in this same sizing traversal.
    Select Case ast.Buffer(curNode)
    Case AST_CHAR, AST_STRING
        nodePlan(curNode) = NODE_NONEMPTY Or NODE_LITERAL
    Case AST_PERIOD, AST_RANGES, AST_INVRANGES
        nodePlan(curNode) = NODE_NONEMPTY
    Case AST_CONCAT
        nodePlan(curNode) = (nodePlan(ast.Buffer(curNode + 1)) Or nodePlan(ast.Buffer(curNode + 2))) And (NODE_NONEMPTY Or NODE_UNSAFE_REPEAT)
    Case AST_DISJ
        nodePlan(curNode) = (nodePlan(ast.Buffer(curNode + 1)) And nodePlan(ast.Buffer(curNode + 2)) And NODE_NONEMPTY) Or _
            ((nodePlan(ast.Buffer(curNode + 1)) Or nodePlan(ast.Buffer(curNode + 2))) And NODE_UNSAFE_REPEAT)
    Case AST_CAPTURE, AST_NAMED, AST_ACTUAL, AST_PLUS_GREEDY, AST_PLUS_HUMBLE
        nodePlan(curNode) = (nodePlan(curNode) And NODE_UNROLL) Or (nodePlan(ast.Buffer(curNode + 1)) And (NODE_NONEMPTY Or NODE_UNSAFE_REPEAT))
        If ast.Buffer(curNode) = AST_PLUS_GREEDY Or ast.Buffer(curNode) = AST_PLUS_HUMBLE Then
            If (nodePlan(curNode) And NODE_NONEMPTY) = 0 Then nodePlan(curNode) = nodePlan(curNode) Or NODE_UNSAFE_REPEAT
        End If
    Case AST_MODIFIER_SCOPE
        nodePlan(curNode) = nodePlan(ast.Buffer(curNode + 1)) And (NODE_NONEMPTY Or NODE_UNSAFE_REPEAT Or NODE_LITERAL)
    Case AST_REPEAT_EXACTLY
        nodePlan(curNode) = (nodePlan(curNode) And (NODE_UNROLL Or NODE_LITERAL)) Or (nodePlan(ast.Buffer(curNode + 1)) And (NODE_NONEMPTY Or NODE_UNSAFE_REPEAT))
    Case AST_CHAR_CONCAT, AST_STRING_CONCAT
        nodePlan(curNode) = NODE_NONEMPTY Or (nodePlan(ast.Buffer(curNode + 1)) And NODE_UNSAFE_REPEAT)
    Case AST_ZEROONE_GREEDY, AST_ZEROONE_HUMBLE, AST_STAR_GREEDY, AST_STAR_HUMBLE, AST_REPEAT_MAX_GREEDY, AST_REPEAT_MAX_HUMBLE
        nodePlan(curNode) = (nodePlan(curNode) And NODE_UNROLL) Or (nodePlan(ast.Buffer(curNode + 1)) And NODE_UNSAFE_REPEAT)
        If (nodePlan(ast.Buffer(curNode + 1)) And NODE_NONEMPTY) = 0 Then nodePlan(curNode) = nodePlan(curNode) Or NODE_UNSAFE_REPEAT
    Case AST_BACKREFERENCE, AST_REPEAT_EXACTLY_POSSESSIVE, AST_REPEAT_MAX_POSSESSIVE, AST_ZEROONE_POSSESSIVE, AST_STAR_POSSESSIVE, _
        AST_ASSERT_POS_LOOKAHEAD, AST_ASSERT_NEG_LOOKAHEAD, AST_ASSERT_POS_LOOKBEHIND, AST_ASSERT_NEG_LOOKBEHIND
        nodePlan(curNode) = NODE_UNSAFE_REPEAT
    End Select
    ' Nullability is computed on return, alongside the existing expansion facts.
    ' FAIL is not nullable even though it also cannot consume a character.
    Select Case ast.Buffer(curNode)
    Case AST_EMPTY, AST_ASSERT_START, AST_ASSERT_END, AST_ASSERT_WORD_BOUNDARY, AST_ASSERT_NOT_WORD_BOUNDARY, _
        AST_ZEROONE_GREEDY, AST_ZEROONE_HUMBLE, AST_STAR_GREEDY, AST_STAR_HUMBLE, _
        AST_REPEAT_MAX_GREEDY, AST_REPEAT_MAX_HUMBLE
        nodePlan(curNode) = nodePlan(curNode) Or NODE_NULLABLE
    Case AST_CONCAT
        nodePlan(curNode) = nodePlan(curNode) Or (nodePlan(ast.Buffer(curNode + 1)) And nodePlan(ast.Buffer(curNode + 2)) And NODE_NULLABLE)
    Case AST_DISJ
        nodePlan(curNode) = nodePlan(curNode) Or ((nodePlan(ast.Buffer(curNode + 1)) Or nodePlan(ast.Buffer(curNode + 2))) And NODE_NULLABLE)
    Case AST_CAPTURE, AST_NAMED, AST_ACTUAL, AST_MODIFIER_SCOPE, AST_PLUS_GREEDY, AST_PLUS_HUMBLE, AST_REPEAT_EXACTLY
        nodePlan(curNode) = nodePlan(curNode) Or (nodePlan(ast.Buffer(curNode + 1)) And NODE_NULLABLE)
    End Select
    ' Tools_RegexEngine: a star or plus over a body that can match empty
    Select Case ast.Buffer(curNode)
    Case AST_STAR_GREEDY, AST_STAR_HUMBLE, AST_PLUS_GREEDY, AST_PLUS_HUMBLE
        If nodePlan(ast.Buffer(curNode + 1)) And NODE_NULLABLE Then NullableLoopSeen = True
    End Select
    sp = sp - esfs
    If sp = 0 Then GoTo BreakLoop
    prevNode = curNode
    sp = sp - 1: tmp = stack(sp)
    returningFromFirstChild = tmp And LONG_FIRST_BIT: curNode = tmp And LONG_ALL_BUT_FIRST_BIT
    GoTo ContinueLoop
TurnToLeftChild:
    If sp >= stackCapacity - esfs Then
        stackCapacity = stackCapacity + stackCapacity \ 2
        ReDim Preserve stack(0 To stackCapacity - 1) As Long
    End If
    Select Case ast.Buffer(curNode)
    Case AST_REPEAT_EXACTLY, AST_REPEAT_MAX_GREEDY, AST_REPEAT_MAX_HUMBLE
        If canExpand Then
            stack(sp) = bytecodeLength + extraLength
            stack(sp + 1) = saveBytecodeLength + extraSaves
        End If
    End Select
    prevNode = curNode
    sp = sp + esfs: stack(sp) = curNode Or LONG_FIRST_BIT: sp = sp + 1
    returningFromFirstChild = 0: curNode = ast.Buffer(curNode + NODE_LCHILD)
    GoTo ContinueLoop
TurnToRightChild:
    prevNode = curNode
    stack(sp) = curNode: sp = sp + 1
    returningFromFirstChild = 0: curNode = ast.Buffer(curNode + NODE_RCHILD)
    GoTo ContinueLoop

BreakLoop:
    originalTotal = bytecodeLength
    ' Todo: Subtracting 4 for the prefix is a hack!
    If Not requiresDfsMatching Then _
        originalTotal = originalTotal + (bytecodeLength - saveBytecodeLength - 4)
    expandedTotal = CDbl(bytecodeLength) + extraLength
    If Not expandedRequiresDfs Then expandedTotal = expandedTotal + (expandedTotal - saveBytecodeLength - extraSaves - 4)
    If canExpand And expandedTotal <= originalTotal + maxExpansion And _
        expandedTotal <= LONG_MAX - 1 - BYTECODE_FIXED_PROLOGUE_LAST_IDX - 3 * identifierTree.nEntries Then
        expandRepeats = True
        bytecodeLength = CLng(expandedTotal)
        requiresDfsMatching = expandedRequiresDfs
    Else
        ' Disable tentative expansion globally, retaining nullability facts.
        ' No second traversal (or scan to clear individual plan entries) is needed.
        expandRepeats = False
        bytecodeLength = CLng(originalTotal)
    End If

    ' Actual bytecode length is
    '     bytecodeLength + fixed prologue length + 1 + 3*identifierTree(N_NODES)
    ' due to captures and final REOP_MATCH.
    ReDim bytecode(0 To bytecodeLength + 1 + BYTECODE_FIXED_PROLOGUE_LAST_IDX _
        + 3 * identifierTree.nEntries) As Long
    bytecode(BYTECODE_IDX_N_IDENTIFIERS) = identifierTree.nEntries
    bytecode(BYTECODE_IDX_PROPERTIES) = _
        BYTECODE_PROPERTY_CASE_INSENSITIVE And caseInsensitive
    If NullableLoopSeen Then bytecode(BYTECODE_IDX_PROPERTIES) = _
        bytecode(BYTECODE_IDX_PROPERTIES) Or BYTECODE_PROPERTY_CAPTURES_BY_DFS ' Tools_RegexEngine
    bytecode(BYTECODE_IDX_REOP_PERFORM_ASSERT) = REOP_PERFORM_ASSERT
    bytecode(BYTECODE_IDX_REOP_MATCH_PREV) = REOP_MATCH_PREV
    bytecode(BYTECODE_IDX_REOP_MATCH_OLD) = REOP_MATCH_OLD
    RedBlackDumpTree bytecode, BYTECODE_IDENTIFIER_MAP_BEGIN, identifierTree
End Sub

'-------------------------------------------------------
' Sub: UnicodeInitialize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexUnicodeSupport ----
Private Sub UnicodeInitialize()
    InitializeUnicodeCanonLookupTable StaticData
    InitializeUnicodeCanonRunsTable StaticData
    UnicodeInitialized = True
End Sub

'-------------------------------------------------------
' Sub: RangeTablesInitialize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub RangeTablesInitialize()
    InitializeRangeTables StaticData
    RangeTablesInitialized = True
End Sub

'-------------------------------------------------------
' Sub: InitializeRangeTables
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   t - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeRangeTables(ByRef t() As Long)
    t(RANGE_TABLE_DIGIT_START + 0) = &H30&
    t(RANGE_TABLE_DIGIT_START + 1) = &H39&

    '---------------------------------

    t(RANGE_TABLE_WHITE_START + 0) = &H9&
    t(RANGE_TABLE_WHITE_START + 1) = &HD&
    t(RANGE_TABLE_WHITE_START + 2) = &H20&
    t(RANGE_TABLE_WHITE_START + 3) = &H20&
    t(RANGE_TABLE_WHITE_START + 4) = &HA0&
    t(RANGE_TABLE_WHITE_START + 5) = &HA0&
    t(RANGE_TABLE_WHITE_START + 6) = &H1680&
    t(RANGE_TABLE_WHITE_START + 7) = &H1680&
    t(RANGE_TABLE_WHITE_START + 8) = &H180E&
    t(RANGE_TABLE_WHITE_START + 9) = &H180E&
    t(RANGE_TABLE_WHITE_START + 10) = &H2000&
    t(RANGE_TABLE_WHITE_START + 11) = &H200A
    t(RANGE_TABLE_WHITE_START + 12) = &H2028&
    t(RANGE_TABLE_WHITE_START + 13) = &H2029&
    t(RANGE_TABLE_WHITE_START + 14) = &H202F
    t(RANGE_TABLE_WHITE_START + 15) = &H202F
    t(RANGE_TABLE_WHITE_START + 16) = &H205F&
    t(RANGE_TABLE_WHITE_START + 17) = &H205F&
    t(RANGE_TABLE_WHITE_START + 18) = &H3000&
    t(RANGE_TABLE_WHITE_START + 19) = &H3000&
    t(RANGE_TABLE_WHITE_START + 20) = &HFEFF&
    t(RANGE_TABLE_WHITE_START + 21) = &HFEFF&

    '---------------------------------

    t(RANGE_TABLE_WORDCHAR_START + 0) = &H30&
    t(RANGE_TABLE_WORDCHAR_START + 1) = &H39&
    t(RANGE_TABLE_WORDCHAR_START + 2) = &H41&
    t(RANGE_TABLE_WORDCHAR_START + 3) = &H5A&
    t(RANGE_TABLE_WORDCHAR_START + 4) = &H5F&
    t(RANGE_TABLE_WORDCHAR_START + 5) = &H5F&
    t(RANGE_TABLE_WORDCHAR_START + 6) = &H61&
    t(RANGE_TABLE_WORDCHAR_START + 7) = &H7A&

    '---------------------------------

    t(RANGE_TABLE_NOTDIGIT_START + 0) = LONG_MIN
    t(RANGE_TABLE_NOTDIGIT_START + 1) = &H2F&
    t(RANGE_TABLE_NOTDIGIT_START + 2) = &H3A&
    t(RANGE_TABLE_NOTDIGIT_START + 3) = LONG_MAX

    '---------------------------------

    t(RANGE_TABLE_NOTWHITE_START + 0) = LONG_MIN
    t(RANGE_TABLE_NOTWHITE_START + 1) = &H8&
    t(RANGE_TABLE_NOTWHITE_START + 2) = &HE&
    t(RANGE_TABLE_NOTWHITE_START + 3) = &H1F&
    t(RANGE_TABLE_NOTWHITE_START + 4) = &H21&
    t(RANGE_TABLE_NOTWHITE_START + 5) = &H9F&
    t(RANGE_TABLE_NOTWHITE_START + 6) = &HA1&
    t(RANGE_TABLE_NOTWHITE_START + 7) = &H167F&
    t(RANGE_TABLE_NOTWHITE_START + 8) = &H1681&
    t(RANGE_TABLE_NOTWHITE_START + 9) = &H180D&
    t(RANGE_TABLE_NOTWHITE_START + 10) = &H180F&
    t(RANGE_TABLE_NOTWHITE_START + 11) = &H1FFF&
    t(RANGE_TABLE_NOTWHITE_START + 12) = &H200B&
    t(RANGE_TABLE_NOTWHITE_START + 13) = &H2027&
    t(RANGE_TABLE_NOTWHITE_START + 14) = &H202A&
    t(RANGE_TABLE_NOTWHITE_START + 15) = &H202E&
    t(RANGE_TABLE_NOTWHITE_START + 16) = &H2030&
    t(RANGE_TABLE_NOTWHITE_START + 17) = &H205E&
    t(RANGE_TABLE_NOTWHITE_START + 18) = &H2060&
    t(RANGE_TABLE_NOTWHITE_START + 19) = &H2FFF&
    t(RANGE_TABLE_NOTWHITE_START + 20) = &H3001&
    t(RANGE_TABLE_NOTWHITE_START + 21) = &HFEFE&
    t(RANGE_TABLE_NOTWHITE_START + 22) = &HFF00&
    t(RANGE_TABLE_NOTWHITE_START + 23) = LONG_MAX

    '---------------------------------

    t(RANGE_TABLE_NOTWORDCHAR_START + 0) = LONG_MIN
    t(RANGE_TABLE_NOTWORDCHAR_START + 1) = &H2F&
    t(RANGE_TABLE_NOTWORDCHAR_START + 2) = &H3A&
    t(RANGE_TABLE_NOTWORDCHAR_START + 3) = &H40&
    t(RANGE_TABLE_NOTWORDCHAR_START + 4) = &H5B&
    t(RANGE_TABLE_NOTWORDCHAR_START + 5) = &H5E&
    t(RANGE_TABLE_NOTWORDCHAR_START + 6) = &H60&
    t(RANGE_TABLE_NOTWORDCHAR_START + 7) = &H60&
    t(RANGE_TABLE_NOTWORDCHAR_START + 8) = &H7B&
    t(RANGE_TABLE_NOTWORDCHAR_START + 9) = LONG_MAX

    '---------------------------------
End Sub

'-------------------------------------------------------
' Function: ReCanonicalizeChar
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   codepoint - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function ReCanonicalizeChar(ByVal codepoint As Long) As Long
    ' ! This function must not alter codepoint if codepoint is negative, as ENDOFINPUT is represented by -1.
    If codepoint And &HFFFF0000 Then ' Codepoint not in [0;&HFFFF&]
        ReCanonicalizeChar = codepoint
    Else
        ReCanonicalizeChar = (codepoint + StaticData(UNICODE_CANON_LOOKUP_TABLE_START + codepoint)) And &HFFFF&
    End If
End Function

'-------------------------------------------------------
' Function: UnicodeIsLineTerminator
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   codepoint - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function UnicodeIsLineTerminator(ByVal codepoint As Long) As Boolean
    ' ! This function must return False for negative values of codepoint, as ENDOFINPUT is represented by -1.
    If codepoint = &HA& Then
        UnicodeIsLineTerminator = True
    ElseIf codepoint = &HD& Then
        UnicodeIsLineTerminator = True
    ElseIf codepoint < &H2028& Then
        UnicodeIsLineTerminator = False
    ElseIf codepoint > &H2029& Then
        UnicodeIsLineTerminator = False
    Else
        UnicodeIsLineTerminator = True
    End If
End Function

'-------------------------------------------------------
' Sub: InitializeUnicodeCanonLookupTable
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   t - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeUnicodeCanonLookupTable(ByRef t() As Long)
    ' Tools_RegexEngine: VBScript.RegExp's case classes, measured (vbscript_casefold.txt
    ' beside build_regex_engine.py); each code unit maps to its class's lowest one.
    Const b As Long = UNICODE_CANON_LOOKUP_TABLE_START

    Dim i As Long

    For i = b + 97 To b + 122: t(i) = -32: Next i
    For i = b + 224 To b + 246: t(i) = -32: Next i
    For i = b + 248 To b + 254: t(i) = -32: Next i
    For i = b + 257 To b + 303 Step 2: t(i) = -1: Next i
    t(b + 304) = -231
    For i = b + 307 To b + 311 Step 2: t(i) = -1: Next i
    For i = b + 314 To b + 328 Step 2: t(i) = -1: Next i
    For i = b + 331 To b + 375 Step 2: t(i) = -1: Next i
    t(b + 376) = -121
    For i = b + 378 To b + 382 Step 2: t(i) = -1: Next i
    t(b + 387) = -1
    t(b + 389) = -1
    t(b + 392) = -1
    t(b + 396) = -1
    t(b + 402) = -1
    t(b + 409) = -1
    For i = b + 417 To b + 421 Step 2: t(i) = -1: Next i
    t(b + 424) = -1
    t(b + 429) = -1
    t(b + 432) = -1
    t(b + 436) = -1
    t(b + 438) = -1
    t(b + 441) = -1
    t(b + 445) = -1
    t(b + 453) = -1
    t(b + 454) = -2
    t(b + 456) = -1
    t(b + 457) = -2
    t(b + 459) = -1
    t(b + 460) = -2
    For i = b + 462 To b + 476 Step 2: t(i) = -1: Next i
    For i = b + 479 To b + 495 Step 2: t(i) = -1: Next i
    t(b + 498) = -1
    t(b + 499) = -2
    t(b + 501) = -1
    For i = b + 507 To b + 535 Step 2: t(i) = -1: Next i
    t(b + 595) = -210
    t(b + 596) = -206
    t(b + 598) = -205
    t(b + 599) = -205
    t(b + 600) = -202
    t(b + 601) = -202
    t(b + 603) = -203
    t(b + 608) = -205
    t(b + 611) = -207
    t(b + 616) = -209
    t(b + 617) = -211
    t(b + 623) = -211
    t(b + 626) = -213
    t(b + 643) = -218
    t(b + 648) = -218
    t(b + 650) = -217
    t(b + 651) = -217
    t(b + 658) = -219
    t(b + 940) = -38
    For i = b + 941 To b + 943: t(i) = -37: Next i
    For i = b + 945 To b + 961: t(i) = -32: Next i
    For i = b + 963 To b + 971: t(i) = -32: Next i
    t(b + 972) = -64
    t(b + 973) = -63
    t(b + 974) = -63
    For i = b + 995 To b + 1007 Step 2: t(i) = -1: Next i
    For i = b + 1072 To b + 1103: t(i) = -32: Next i
    For i = b + 1105 To b + 1116: t(i) = -80: Next i
    t(b + 1118) = -80
    t(b + 1119) = -80
    For i = b + 1121 To b + 1153 Step 2: t(i) = -1: Next i
    For i = b + 1169 To b + 1215 Step 2: t(i) = -1: Next i
    t(b + 1218) = -1
    t(b + 1220) = -1
    t(b + 1224) = -1
    t(b + 1228) = -1
    For i = b + 1233 To b + 1259 Step 2: t(i) = -1: Next i
    For i = b + 1263 To b + 1269 Step 2: t(i) = -1: Next i
    t(b + 1273) = -1
    For i = b + 1377 To b + 1414: t(i) = -48: Next i
    For i = b + 4304 To b + 4341: t(i) = -48: Next i
    For i = b + 7681 To b + 7829 Step 2: t(i) = -1: Next i
    For i = b + 7841 To b + 7929 Step 2: t(i) = -1: Next i
    For i = b + 7944 To b + 7951: t(i) = -8: Next i
    For i = b + 7960 To b + 7965: t(i) = -8: Next i
    For i = b + 7976 To b + 7983: t(i) = -8: Next i
    For i = b + 7992 To b + 7999: t(i) = -8: Next i
    For i = b + 8008 To b + 8013: t(i) = -8: Next i
    For i = b + 8025 To b + 8031 Step 2: t(i) = -8: Next i
    For i = b + 8040 To b + 8047: t(i) = -8: Next i
    For i = b + 8072 To b + 8079: t(i) = -8: Next i
    For i = b + 8088 To b + 8095: t(i) = -8: Next i
    For i = b + 8104 To b + 8111: t(i) = -8: Next i
    t(b + 8120) = -8
    t(b + 8121) = -8
    t(b + 8122) = -74
    t(b + 8123) = -74
    t(b + 8124) = -9
    For i = b + 8136 To b + 8139: t(i) = -86: Next i
    t(b + 8140) = -9
    t(b + 8152) = -8
    t(b + 8153) = -8
    t(b + 8154) = -100
    t(b + 8155) = -100
    t(b + 8168) = -8
    t(b + 8169) = -8
    t(b + 8170) = -112
    t(b + 8171) = -112
    t(b + 8172) = -7
    t(b + 8184) = -128
    t(b + 8185) = -128
    t(b + 8186) = -126
    t(b + 8187) = -126
    t(b + 8188) = -9
    For i = b + 8560 To b + 8575: t(i) = -16: Next i
    For i = b + 9424 To b + 9449: t(i) = -26: Next i
    For i = b + 65345 To b + 65370: t(i) = -32: Next i
End Sub

'-------------------------------------------------------
' Sub: InitializeUnicodeCanonRunsTable
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   t - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeUnicodeCanonRunsTable(ByRef t() As Long)
    ' Tools_RegexEngine: every code unit where the lookup table's delta changes.
    Const b As Long = UNICODE_CANON_RUNS_TABLE_START
    t(b + 0) = 97
    t(b + 1) = 123
    t(b + 2) = 224
    t(b + 3) = 247
    t(b + 4) = 248
    t(b + 5) = 255
    t(b + 6) = 257
    t(b + 7) = 258
    t(b + 8) = 259
    t(b + 9) = 260
    t(b + 10) = 261
    t(b + 11) = 262
    t(b + 12) = 263
    t(b + 13) = 264
    t(b + 14) = 265
    t(b + 15) = 266
    t(b + 16) = 267
    t(b + 17) = 268
    t(b + 18) = 269
    t(b + 19) = 270
    t(b + 20) = 271
    t(b + 21) = 272
    t(b + 22) = 273
    t(b + 23) = 274
    t(b + 24) = 275
    t(b + 25) = 276
    t(b + 26) = 277
    t(b + 27) = 278
    t(b + 28) = 279
    t(b + 29) = 280
    t(b + 30) = 281
    t(b + 31) = 282
    t(b + 32) = 283
    t(b + 33) = 284
    t(b + 34) = 285
    t(b + 35) = 286
    t(b + 36) = 287
    t(b + 37) = 288
    t(b + 38) = 289
    t(b + 39) = 290
    t(b + 40) = 291
    t(b + 41) = 292
    t(b + 42) = 293
    t(b + 43) = 294
    t(b + 44) = 295
    t(b + 45) = 296
    t(b + 46) = 297
    t(b + 47) = 298
    t(b + 48) = 299
    t(b + 49) = 300
    t(b + 50) = 301
    t(b + 51) = 302
    t(b + 52) = 303
    t(b + 53) = 304
    t(b + 54) = 305
    t(b + 55) = 307
    t(b + 56) = 308
    t(b + 57) = 309
    t(b + 58) = 310
    t(b + 59) = 311
    t(b + 60) = 312
    t(b + 61) = 314
    t(b + 62) = 315
    t(b + 63) = 316
    t(b + 64) = 317
    t(b + 65) = 318
    t(b + 66) = 319
    t(b + 67) = 320
    t(b + 68) = 321
    t(b + 69) = 322
    t(b + 70) = 323
    t(b + 71) = 324
    t(b + 72) = 325
    t(b + 73) = 326
    t(b + 74) = 327
    t(b + 75) = 328
    t(b + 76) = 329
    t(b + 77) = 331
    t(b + 78) = 332
    t(b + 79) = 333
    t(b + 80) = 334
    t(b + 81) = 335
    t(b + 82) = 336
    t(b + 83) = 337
    t(b + 84) = 338
    t(b + 85) = 339
    t(b + 86) = 340
    t(b + 87) = 341
    t(b + 88) = 342
    t(b + 89) = 343
    t(b + 90) = 344
    t(b + 91) = 345
    t(b + 92) = 346
    t(b + 93) = 347
    t(b + 94) = 348
    t(b + 95) = 349
    t(b + 96) = 350
    t(b + 97) = 351
    t(b + 98) = 352
    t(b + 99) = 353
    t(b + 100) = 354
    t(b + 101) = 355
    t(b + 102) = 356
    t(b + 103) = 357
    t(b + 104) = 358
    t(b + 105) = 359
    t(b + 106) = 360
    t(b + 107) = 361
    t(b + 108) = 362
    t(b + 109) = 363
    t(b + 110) = 364
    t(b + 111) = 365
    t(b + 112) = 366
    t(b + 113) = 367
    t(b + 114) = 368
    t(b + 115) = 369
    t(b + 116) = 370
    t(b + 117) = 371
    t(b + 118) = 372
    t(b + 119) = 373
    t(b + 120) = 374
    t(b + 121) = 375
    t(b + 122) = 376
    t(b + 123) = 377
    t(b + 124) = 378
    t(b + 125) = 379
    t(b + 126) = 380
    t(b + 127) = 381
    t(b + 128) = 382
    t(b + 129) = 383
    t(b + 130) = 387
    t(b + 131) = 388
    t(b + 132) = 389
    t(b + 133) = 390
    t(b + 134) = 392
    t(b + 135) = 393
    t(b + 136) = 396
    t(b + 137) = 397
    t(b + 138) = 402
    t(b + 139) = 403
    t(b + 140) = 409
    t(b + 141) = 410
    t(b + 142) = 417
    t(b + 143) = 418
    t(b + 144) = 419
    t(b + 145) = 420
    t(b + 146) = 421
    t(b + 147) = 422
    t(b + 148) = 424
    t(b + 149) = 425
    t(b + 150) = 429
    t(b + 151) = 430
    t(b + 152) = 432
    t(b + 153) = 433
    t(b + 154) = 436
    t(b + 155) = 437
    t(b + 156) = 438
    t(b + 157) = 439
    t(b + 158) = 441
    t(b + 159) = 442
    t(b + 160) = 445
    t(b + 161) = 446
    t(b + 162) = 453
    t(b + 163) = 454
    t(b + 164) = 455
    t(b + 165) = 456
    t(b + 166) = 457
    t(b + 167) = 458
    t(b + 168) = 459
    t(b + 169) = 460
    t(b + 170) = 461
    t(b + 171) = 462
    t(b + 172) = 463
    t(b + 173) = 464
    t(b + 174) = 465
    t(b + 175) = 466
    t(b + 176) = 467
    t(b + 177) = 468
    t(b + 178) = 469
    t(b + 179) = 470
    t(b + 180) = 471
    t(b + 181) = 472
    t(b + 182) = 473
    t(b + 183) = 474
    t(b + 184) = 475
    t(b + 185) = 476
    t(b + 186) = 477
    t(b + 187) = 479
    t(b + 188) = 480
    t(b + 189) = 481
    t(b + 190) = 482
    t(b + 191) = 483
    t(b + 192) = 484
    t(b + 193) = 485
    t(b + 194) = 486
    t(b + 195) = 487
    t(b + 196) = 488
    t(b + 197) = 489
    t(b + 198) = 490
    t(b + 199) = 491
    t(b + 200) = 492
    t(b + 201) = 493
    t(b + 202) = 494
    t(b + 203) = 495
    t(b + 204) = 496
    t(b + 205) = 498
    t(b + 206) = 499
    t(b + 207) = 500
    t(b + 208) = 501
    t(b + 209) = 502
    t(b + 210) = 507
    t(b + 211) = 508
    t(b + 212) = 509
    t(b + 213) = 510
    t(b + 214) = 511
    t(b + 215) = 512
    t(b + 216) = 513
    t(b + 217) = 514
    t(b + 218) = 515
    t(b + 219) = 516
    t(b + 220) = 517
    t(b + 221) = 518
    t(b + 222) = 519
    t(b + 223) = 520
    t(b + 224) = 521
    t(b + 225) = 522
    t(b + 226) = 523
    t(b + 227) = 524
    t(b + 228) = 525
    t(b + 229) = 526
    t(b + 230) = 527
    t(b + 231) = 528
    t(b + 232) = 529
    t(b + 233) = 530
    t(b + 234) = 531
    t(b + 235) = 532
    t(b + 236) = 533
    t(b + 237) = 534
    t(b + 238) = 535
    t(b + 239) = 536
    t(b + 240) = 595
    t(b + 241) = 596
    t(b + 242) = 597
    t(b + 243) = 598
    t(b + 244) = 600
    t(b + 245) = 602
    t(b + 246) = 603
    t(b + 247) = 604
    t(b + 248) = 608
    t(b + 249) = 609
    t(b + 250) = 611
    t(b + 251) = 612
    t(b + 252) = 616
    t(b + 253) = 617
    t(b + 254) = 618
    t(b + 255) = 623
    t(b + 256) = 624
    t(b + 257) = 626
    t(b + 258) = 627
    t(b + 259) = 643
    t(b + 260) = 644
    t(b + 261) = 648
    t(b + 262) = 649
    t(b + 263) = 650
    t(b + 264) = 652
    t(b + 265) = 658
    t(b + 266) = 659
    t(b + 267) = 940
    t(b + 268) = 941
    t(b + 269) = 944
    t(b + 270) = 945
    t(b + 271) = 962
    t(b + 272) = 963
    t(b + 273) = 972
    t(b + 274) = 973
    t(b + 275) = 975
    t(b + 276) = 995
    t(b + 277) = 996
    t(b + 278) = 997
    t(b + 279) = 998
    t(b + 280) = 999
    t(b + 281) = 1000
    t(b + 282) = 1001
    t(b + 283) = 1002
    t(b + 284) = 1003
    t(b + 285) = 1004
    t(b + 286) = 1005
    t(b + 287) = 1006
    t(b + 288) = 1007
    t(b + 289) = 1008
    t(b + 290) = 1072
    t(b + 291) = 1104
    t(b + 292) = 1105
    t(b + 293) = 1117
    t(b + 294) = 1118
    t(b + 295) = 1120
    t(b + 296) = 1121
    t(b + 297) = 1122
    t(b + 298) = 1123
    t(b + 299) = 1124
    t(b + 300) = 1125
    t(b + 301) = 1126
    t(b + 302) = 1127
    t(b + 303) = 1128
    t(b + 304) = 1129
    t(b + 305) = 1130
    t(b + 306) = 1131
    t(b + 307) = 1132
    t(b + 308) = 1133
    t(b + 309) = 1134
    t(b + 310) = 1135
    t(b + 311) = 1136
    t(b + 312) = 1137
    t(b + 313) = 1138
    t(b + 314) = 1139
    t(b + 315) = 1140
    t(b + 316) = 1141
    t(b + 317) = 1142
    t(b + 318) = 1143
    t(b + 319) = 1144
    t(b + 320) = 1145
    t(b + 321) = 1146
    t(b + 322) = 1147
    t(b + 323) = 1148
    t(b + 324) = 1149
    t(b + 325) = 1150
    t(b + 326) = 1151
    t(b + 327) = 1152
    t(b + 328) = 1153
    t(b + 329) = 1154
    t(b + 330) = 1169
    t(b + 331) = 1170
    t(b + 332) = 1171
    t(b + 333) = 1172
    t(b + 334) = 1173
    t(b + 335) = 1174
    t(b + 336) = 1175
    t(b + 337) = 1176
    t(b + 338) = 1177
    t(b + 339) = 1178
    t(b + 340) = 1179
    t(b + 341) = 1180
    t(b + 342) = 1181
    t(b + 343) = 1182
    t(b + 344) = 1183
    t(b + 345) = 1184
    t(b + 346) = 1185
    t(b + 347) = 1186
    t(b + 348) = 1187
    t(b + 349) = 1188
    t(b + 350) = 1189
    t(b + 351) = 1190
    t(b + 352) = 1191
    t(b + 353) = 1192
    t(b + 354) = 1193
    t(b + 355) = 1194
    t(b + 356) = 1195
    t(b + 357) = 1196
    t(b + 358) = 1197
    t(b + 359) = 1198
    t(b + 360) = 1199
    t(b + 361) = 1200
    t(b + 362) = 1201
    t(b + 363) = 1202
    t(b + 364) = 1203
    t(b + 365) = 1204
    t(b + 366) = 1205
    t(b + 367) = 1206
    t(b + 368) = 1207
    t(b + 369) = 1208
    t(b + 370) = 1209
    t(b + 371) = 1210
    t(b + 372) = 1211
    t(b + 373) = 1212
    t(b + 374) = 1213
    t(b + 375) = 1214
    t(b + 376) = 1215
    t(b + 377) = 1216
    t(b + 378) = 1218
    t(b + 379) = 1219
    t(b + 380) = 1220
    t(b + 381) = 1221
    t(b + 382) = 1224
    t(b + 383) = 1225
    t(b + 384) = 1228
    t(b + 385) = 1229
    t(b + 386) = 1233
    t(b + 387) = 1234
    t(b + 388) = 1235
    t(b + 389) = 1236
    t(b + 390) = 1237
    t(b + 391) = 1238
    t(b + 392) = 1239
    t(b + 393) = 1240
    t(b + 394) = 1241
    t(b + 395) = 1242
    t(b + 396) = 1243
    t(b + 397) = 1244
    t(b + 398) = 1245
    t(b + 399) = 1246
    t(b + 400) = 1247
    t(b + 401) = 1248
    t(b + 402) = 1249
    t(b + 403) = 1250
    t(b + 404) = 1251
    t(b + 405) = 1252
    t(b + 406) = 1253
    t(b + 407) = 1254
    t(b + 408) = 1255
    t(b + 409) = 1256
    t(b + 410) = 1257
    t(b + 411) = 1258
    t(b + 412) = 1259
    t(b + 413) = 1260
    t(b + 414) = 1263
    t(b + 415) = 1264
    t(b + 416) = 1265
    t(b + 417) = 1266
    t(b + 418) = 1267
    t(b + 419) = 1268
    t(b + 420) = 1269
    t(b + 421) = 1270
    t(b + 422) = 1273
    t(b + 423) = 1274
    t(b + 424) = 1377
    t(b + 425) = 1415
    t(b + 426) = 4304
    t(b + 427) = 4342
    t(b + 428) = 7681
    t(b + 429) = 7682
    t(b + 430) = 7683
    t(b + 431) = 7684
    t(b + 432) = 7685
    t(b + 433) = 7686
    t(b + 434) = 7687
    t(b + 435) = 7688
    t(b + 436) = 7689
    t(b + 437) = 7690
    t(b + 438) = 7691
    t(b + 439) = 7692
    t(b + 440) = 7693
    t(b + 441) = 7694
    t(b + 442) = 7695
    t(b + 443) = 7696
    t(b + 444) = 7697
    t(b + 445) = 7698
    t(b + 446) = 7699
    t(b + 447) = 7700
    t(b + 448) = 7701
    t(b + 449) = 7702
    t(b + 450) = 7703
    t(b + 451) = 7704
    t(b + 452) = 7705
    t(b + 453) = 7706
    t(b + 454) = 7707
    t(b + 455) = 7708
    t(b + 456) = 7709
    t(b + 457) = 7710
    t(b + 458) = 7711
    t(b + 459) = 7712
    t(b + 460) = 7713
    t(b + 461) = 7714
    t(b + 462) = 7715
    t(b + 463) = 7716
    t(b + 464) = 7717
    t(b + 465) = 7718
    t(b + 466) = 7719
    t(b + 467) = 7720
    t(b + 468) = 7721
    t(b + 469) = 7722
    t(b + 470) = 7723
    t(b + 471) = 7724
    t(b + 472) = 7725
    t(b + 473) = 7726
    t(b + 474) = 7727
    t(b + 475) = 7728
    t(b + 476) = 7729
    t(b + 477) = 7730
    t(b + 478) = 7731
    t(b + 479) = 7732
    t(b + 480) = 7733
    t(b + 481) = 7734
    t(b + 482) = 7735
    t(b + 483) = 7736
    t(b + 484) = 7737
    t(b + 485) = 7738
    t(b + 486) = 7739
    t(b + 487) = 7740
    t(b + 488) = 7741
    t(b + 489) = 7742
    t(b + 490) = 7743
    t(b + 491) = 7744
    t(b + 492) = 7745
    t(b + 493) = 7746
    t(b + 494) = 7747
    t(b + 495) = 7748
    t(b + 496) = 7749
    t(b + 497) = 7750
    t(b + 498) = 7751
    t(b + 499) = 7752
    t(b + 500) = 7753
    t(b + 501) = 7754
    t(b + 502) = 7755
    t(b + 503) = 7756
    t(b + 504) = 7757
    t(b + 505) = 7758
    t(b + 506) = 7759
    t(b + 507) = 7760
    t(b + 508) = 7761
    t(b + 509) = 7762
    t(b + 510) = 7763
    t(b + 511) = 7764
    t(b + 512) = 7765
    t(b + 513) = 7766
    t(b + 514) = 7767
    t(b + 515) = 7768
    t(b + 516) = 7769
    t(b + 517) = 7770
    t(b + 518) = 7771
    t(b + 519) = 7772
    t(b + 520) = 7773
    t(b + 521) = 7774
    t(b + 522) = 7775
    t(b + 523) = 7776
    t(b + 524) = 7777
    t(b + 525) = 7778
    t(b + 526) = 7779
    t(b + 527) = 7780
    t(b + 528) = 7781
    t(b + 529) = 7782
    t(b + 530) = 7783
    t(b + 531) = 7784
    t(b + 532) = 7785
    t(b + 533) = 7786
    t(b + 534) = 7787
    t(b + 535) = 7788
    t(b + 536) = 7789
    t(b + 537) = 7790
    t(b + 538) = 7791
    t(b + 539) = 7792
    t(b + 540) = 7793
    t(b + 541) = 7794
    t(b + 542) = 7795
    t(b + 543) = 7796
    t(b + 544) = 7797
    t(b + 545) = 7798
    t(b + 546) = 7799
    t(b + 547) = 7800
    t(b + 548) = 7801
    t(b + 549) = 7802
    t(b + 550) = 7803
    t(b + 551) = 7804
    t(b + 552) = 7805
    t(b + 553) = 7806
    t(b + 554) = 7807
    t(b + 555) = 7808
    t(b + 556) = 7809
    t(b + 557) = 7810
    t(b + 558) = 7811
    t(b + 559) = 7812
    t(b + 560) = 7813
    t(b + 561) = 7814
    t(b + 562) = 7815
    t(b + 563) = 7816
    t(b + 564) = 7817
    t(b + 565) = 7818
    t(b + 566) = 7819
    t(b + 567) = 7820
    t(b + 568) = 7821
    t(b + 569) = 7822
    t(b + 570) = 7823
    t(b + 571) = 7824
    t(b + 572) = 7825
    t(b + 573) = 7826
    t(b + 574) = 7827
    t(b + 575) = 7828
    t(b + 576) = 7829
    t(b + 577) = 7830
    t(b + 578) = 7841
    t(b + 579) = 7842
    t(b + 580) = 7843
    t(b + 581) = 7844
    t(b + 582) = 7845
    t(b + 583) = 7846
    t(b + 584) = 7847
    t(b + 585) = 7848
    t(b + 586) = 7849
    t(b + 587) = 7850
    t(b + 588) = 7851
    t(b + 589) = 7852
    t(b + 590) = 7853
    t(b + 591) = 7854
    t(b + 592) = 7855
    t(b + 593) = 7856
    t(b + 594) = 7857
    t(b + 595) = 7858
    t(b + 596) = 7859
    t(b + 597) = 7860
    t(b + 598) = 7861
    t(b + 599) = 7862
    t(b + 600) = 7863
    t(b + 601) = 7864
    t(b + 602) = 7865
    t(b + 603) = 7866
    t(b + 604) = 7867
    t(b + 605) = 7868
    t(b + 606) = 7869
    t(b + 607) = 7870
    t(b + 608) = 7871
    t(b + 609) = 7872
    t(b + 610) = 7873
    t(b + 611) = 7874
    t(b + 612) = 7875
    t(b + 613) = 7876
    t(b + 614) = 7877
    t(b + 615) = 7878
    t(b + 616) = 7879
    t(b + 617) = 7880
    t(b + 618) = 7881
    t(b + 619) = 7882
    t(b + 620) = 7883
    t(b + 621) = 7884
    t(b + 622) = 7885
    t(b + 623) = 7886
    t(b + 624) = 7887
    t(b + 625) = 7888
    t(b + 626) = 7889
    t(b + 627) = 7890
    t(b + 628) = 7891
    t(b + 629) = 7892
    t(b + 630) = 7893
    t(b + 631) = 7894
    t(b + 632) = 7895
    t(b + 633) = 7896
    t(b + 634) = 7897
    t(b + 635) = 7898
    t(b + 636) = 7899
    t(b + 637) = 7900
    t(b + 638) = 7901
    t(b + 639) = 7902
    t(b + 640) = 7903
    t(b + 641) = 7904
    t(b + 642) = 7905
    t(b + 643) = 7906
    t(b + 644) = 7907
    t(b + 645) = 7908
    t(b + 646) = 7909
    t(b + 647) = 7910
    t(b + 648) = 7911
    t(b + 649) = 7912
    t(b + 650) = 7913
    t(b + 651) = 7914
    t(b + 652) = 7915
    t(b + 653) = 7916
    t(b + 654) = 7917
    t(b + 655) = 7918
    t(b + 656) = 7919
    t(b + 657) = 7920
    t(b + 658) = 7921
    t(b + 659) = 7922
    t(b + 660) = 7923
    t(b + 661) = 7924
    t(b + 662) = 7925
    t(b + 663) = 7926
    t(b + 664) = 7927
    t(b + 665) = 7928
    t(b + 666) = 7929
    t(b + 667) = 7930
    t(b + 668) = 7944
    t(b + 669) = 7952
    t(b + 670) = 7960
    t(b + 671) = 7966
    t(b + 672) = 7976
    t(b + 673) = 7984
    t(b + 674) = 7992
    t(b + 675) = 8000
    t(b + 676) = 8008
    t(b + 677) = 8014
    t(b + 678) = 8025
    t(b + 679) = 8026
    t(b + 680) = 8027
    t(b + 681) = 8028
    t(b + 682) = 8029
    t(b + 683) = 8030
    t(b + 684) = 8031
    t(b + 685) = 8032
    t(b + 686) = 8040
    t(b + 687) = 8048
    t(b + 688) = 8072
    t(b + 689) = 8080
    t(b + 690) = 8088
    t(b + 691) = 8096
    t(b + 692) = 8104
    t(b + 693) = 8112
    t(b + 694) = 8120
    t(b + 695) = 8122
    t(b + 696) = 8124
    t(b + 697) = 8125
    t(b + 698) = 8136
    t(b + 699) = 8140
    t(b + 700) = 8141
    t(b + 701) = 8152
    t(b + 702) = 8154
    t(b + 703) = 8156
    t(b + 704) = 8168
    t(b + 705) = 8170
    t(b + 706) = 8172
    t(b + 707) = 8173
    t(b + 708) = 8184
    t(b + 709) = 8186
    t(b + 710) = 8188
    t(b + 711) = 8189
    t(b + 712) = 8560
    t(b + 713) = 8576
    t(b + 714) = 9424
    t(b + 715) = 9450
    t(b + 716) = 65345
    t(b + 717) = 65371
End Sub

'-------------------------------------------------------
' Sub: EmitPredefinedRange
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outBuffer - see vba-regex
'   source - see vba-regex
'   sourceStart - see vba-regex
'   sourceLength - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexRanges ----
Private Sub EmitPredefinedRange( _
    ByRef outBuffer As ArrayBuffer, ByRef source() As Long, ByVal sourceStart As Long, ByVal sourceLength As Long _
)
    Dim i As Long, j As Long

    With outBuffer
        i = .Length
        AppendUnspecified outBuffer, sourceLength
        j = sourceStart + sourceLength - 2
        Do While j >= sourceStart
            .Buffer(i) = source(j): i = i + 1
            .Buffer(i) = source(j + 1): i = i + 1
            j = j - 2
        Loop
    End With
End Sub

'-------------------------------------------------------
' Sub: RegexpGenerateRanges
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outBuffer - see vba-regex
'   caseInsensitive - see vba-regex
'   r1 - see vba-regex
'   r2 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub RegexpGenerateRanges(ByRef outBuffer As ArrayBuffer, _
    ByVal caseInsensitive As Boolean, ByVal r1 As Long, ByVal r2 As Long _
)
    Dim a As Long, b As Long, m As Long, d As Long, ub As Long, lastDelta As Long
    Dim r As Long, rc As Long

    If Not caseInsensitive Then
        AppendLong outBuffer, r1
        AppendLong outBuffer, r2
        Exit Sub
    End If

    rc = ReCanonicalizeChar(r1)
    lastDelta = rc - r1
    AppendLong outBuffer, rc

    a = UNICODE_CANON_RUNS_TABLE_START - 1
    ub = a + UNICODE_CANON_RUNS_TABLE_LENGTH

    If StaticData(ub) > r1 Then
        ' Find the index of the first element larger than r1.
        ' The index is guaranteed to be in the interval (a;b].
        b = ub
        Do
            d = b - a
            If d = 1 Then Exit Do
            m = a + d \ 2
            If StaticData(m) > r1 Then b = m Else a = m
        Loop

        ' Now b is the index of the first element larger than r1.
        Do
            r = StaticData(b)
            If r > r2 Then Exit Do
            AppendLong outBuffer, r - 1 + lastDelta

            rc = ReCanonicalizeChar(r)
            AppendLong outBuffer, rc
            lastDelta = rc - r

            If b = ub Then Exit Do
            b = b + 1
        Loop
    End If

    AppendLong outBuffer, r2 + lastDelta
End Sub

'-------------------------------------------------------
' Sub: RedBlackDumpTree
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   target - see vba-regex
'   targetStartIdx - see vba-regex
'   tree - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexIdentifierSupport ----
Private Sub RedBlackDumpTree(ByRef target() As Long, ByVal targetStartIdx As Long, ByRef tree As IdentifierTreeTy)
    Dim targetIdx As Long, currentNode As Long, nextNode As Long

    If tree.nEntries = 0 Then Exit Sub

    targetIdx = targetStartIdx

    currentNode = tree.root
    Do
        nextNode = tree.Buffer(currentNode).rbChild(0)
        If nextNode = -1 Then Exit Do
        currentNode = nextNode
    Loop

    Do
        ' handle current node
        target(targetIdx) = tree.Buffer(currentNode).reference.start: targetIdx = targetIdx + 1
        target(targetIdx) = tree.Buffer(currentNode).reference.Length: targetIdx = targetIdx + 1
        target(targetIdx) = tree.Buffer(currentNode).identifierId: targetIdx = targetIdx + 1

        nextNode = tree.Buffer(currentNode).rbChild(1)
        If nextNode <> -1 Then
            ' right-hand child exists
            ' -> go to leftmost descendant of right-hand child
            currentNode = nextNode
            Do
                nextNode = tree.Buffer(currentNode).rbChild(0)
                If nextNode = -1 Then Exit Do
                currentNode = nextNode
            Loop
        Else
            ' right-hand child does not exist
            ' -> go to first ancestor for which our subtree is the left-hand subtree
            Do
                nextNode = tree.Buffer(currentNode).rbParent
                If nextNode = -1 Then Exit Sub
                If currentNode = tree.Buffer(nextNode).rbChild(0) Then Exit Do
                currentNode = nextNode
            Loop
            currentNode = nextNode
        End If
    Loop
End Sub

'-------------------------------------------------------
' Function: RedBlackFindOrInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lake - see vba-regex
'   tree - see vba-regex
'   vReference - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function RedBlackFindOrInsert(ByRef lake As String, ByRef tree As IdentifierTreeTy, ByRef vReference As StartLengthPair) As Long
    Dim parent As Long, found As Long
    Dim asRightHandChild As Boolean

    found = RedBlackFindPosition(parent, asRightHandChild, lake, tree, vReference)
    If found = -1 Then
        If tree.nEntries = tree.bufferCapacity Then
            tree.bufferCapacity = tree.bufferCapacity + (tree.bufferCapacity + 16) \ 2
            ReDim Preserve tree.Buffer(0 To tree.bufferCapacity - 1) As IdentifierTreeNode
        End If
        With tree.Buffer(tree.nEntries)
            .reference = vReference
            .identifierId = tree.nEntries
        End With
        RedBlackInsert tree, tree.nEntries, parent, asRightHandChild
        RedBlackFindOrInsert = tree.nEntries
        tree.nEntries = tree.nEntries + 1
    Else
        RedBlackFindOrInsert = tree.Buffer(found).identifierId
    End If
End Function

'-------------------------------------------------------
' Function: RedBlackComparator
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lake - see vba-regex
'   v1 - see vba-regex
'   v2 - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function RedBlackComparator(ByRef lake As String, ByRef v1 As StartLengthPair, ByRef v2 As StartLengthPair) As Long
    If v1.Length < v2.Length Then RedBlackComparator = -1: Exit Function
    If v1.Length > v2.Length Then RedBlackComparator = 1: Exit Function
    RedBlackComparator = StrComp( _
        Mid$(lake, v1.start, v1.Length), _
        Mid$(lake, v2.start, v2.Length), _
        vbBinaryCompare _
    )
End Function

'-------------------------------------------------------
' Function: RedBlackFindPosition
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outParent - see vba-regex
'   outAsRightHandChild - see vba-regex
'   lake - see vba-regex
'   tree - see vba-regex
'   vReference - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' returns
' * index of node if node was found; in that case out parameters will remain unchanged
' * -1 otherwise, then the out parameters will indicate where the new node would have to be inserted
Private Function RedBlackFindPosition( _
    ByRef outParent As Long, ByRef outAsRightHandChild As Boolean, _
    ByRef lake As String, ByRef tree As IdentifierTreeTy, _
    ByRef vReference As StartLengthPair _
) As Long
    Dim cmp As Long, cur As Long, p As Long, rhc As Boolean

    cur = tree.root: p = -1: rhc = False
    Do Until cur = -1
        cmp = RedBlackComparator(lake, vReference, tree.Buffer(cur).reference)
        If cmp < 0 Then
            p = cur: rhc = False
            cur = tree.Buffer(cur).rbChild(0)
        ElseIf cmp = 0 Then
            RedBlackFindPosition = cur
            Exit Function
        Else
            p = cur: rhc = True
            cur = tree.Buffer(cur).rbChild(1)
        End If
    Loop
    outParent = p: outAsRightHandChild = rhc: RedBlackFindPosition = -1
End Function

'-------------------------------------------------------
' Sub: RedBlackInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   tree - see vba-regex
'   newNode - see vba-regex
'   parent - see vba-regex
'   asRightHandChild - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Algorithm adapted from https://en.wikipedia.org/w/index.php?title=Red%E2%80%93black_tree&oldid=1150140777
Private Sub RedBlackInsert( _
    ByRef tree As IdentifierTreeTy, _
    ByVal newNode As Long, ByVal parent As Long, ByVal asRightHandChild As Boolean _
)
    Dim g As Long, u As Long, p As Long, n As Long, pIsRhc As Boolean
    Dim gg As Long, b As Long, c As Long, x As Long, y As Long, z As Long, nIsRhc As Boolean

    With tree.Buffer(newNode)
        .rbIsBlack = False
        .rbChild(0) = -1
        .rbChild(1) = -1
        .rbParent = parent
    End With
    If parent = -1 Then
        tree.root = newNode
        Exit Sub
    End If

    tree.Buffer(parent).rbChild(-asRightHandChild) = newNode

    n = newNode: p = parent
    Do
        If tree.Buffer(p).rbIsBlack Then Exit Sub
        ' p red
        g = tree.Buffer(p).rbParent
        If g = -1 Then ' p red and root
            tree.Buffer(p).rbIsBlack = True
            Exit Sub
        End If
        ' p red and not root (g exists)
        ' u is supposed to refer to the brother of p
        pIsRhc = tree.Buffer(g).rbChild(1) = p
        u = tree.Buffer(g).rbChild(1 + pIsRhc)
        If u = -1 Then GoTo ExitWithRotation
        If tree.Buffer(u).rbIsBlack Then GoTo ExitWithRotation

        ' p and u red, g exists
        tree.Buffer(p).rbIsBlack = True
        tree.Buffer(u).rbIsBlack = True
        tree.Buffer(g).rbIsBlack = False
        n = g
        p = tree.Buffer(n).rbParent
    Loop Until p = -1
    Exit Sub

ExitWithRotation: ' p red and u black (or does not exist), g exists
    ' For an explanation of the following, see
    '   https://en.wikibooks.org/w/index.php?title=F_Sharp_Programming/Advanced_Data_Structures&oldid=4052491 ,
    '   Section 3.1 ("Red Black Trees"), second diagram (following the sentence "The center tree is the balanced version.").
    nIsRhc = tree.Buffer(p).rbChild(1) = n
    If pIsRhc = nIsRhc Then ' outer child
        y = p
        If pIsRhc Then
            b = tree.Buffer(p).rbChild(0): c = tree.Buffer(n).rbChild(0): x = g: z = n
        Else
            b = tree.Buffer(n).rbChild(1): c = tree.Buffer(p).rbChild(1): x = n: z = g
        End If
    Else ' inner child
        y = n: With tree.Buffer(n): b = .rbChild(0): c = .rbChild(1): End With
        If pIsRhc Then
            x = g: z = p
        Else
            x = p: z = g
        End If
    End If

    gg = tree.Buffer(g).rbParent

    With tree.Buffer(x): .rbIsBlack = False: .rbParent = y: .rbChild(1) = b: End With
    With tree.Buffer(y): .rbIsBlack = True: .rbParent = gg: .rbChild(0) = x: .rbChild(1) = z: End With
    With tree.Buffer(z): .rbIsBlack = False: .rbParent = y: .rbChild(0) = c: End With

    If b <> -1 Then tree.Buffer(b).rbParent = x
    If c <> -1 Then tree.Buffer(c).rbParent = z

    If gg = -1 Then
        tree.root = y
    Else
        With tree.Buffer(gg): .rbChild(-(.rbChild(1) = g)) = y: End With
    End If
End Sub

'-------------------------------------------------------
' Sub: Initialize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'   inputStr - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexLexer ----
Private Sub Initialize(ByRef lexCtx As LexerContext, ByRef inputStr As String)
    With lexCtx
        .inputStr = inputStr
        .iEnd = Len(.inputStr)
        .iCurrent = 0
        .currentCharacter = Not LEXER_ENDOFINPUT ' value does not matter, as long as it does not equal LEXER_ENDOFINPUT

        .identifierTree.nEntries = 0
        .identifierTree.root = -1
    End With
    Advance lexCtx
End Sub

'-------------------------------------------------------
' Sub: ParseReToken
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'   outToken - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
'
'  Parse a RegExp token.  The grammar is described in E5 Section 15.10.
'  Terminal constructions (such as quantifiers) are parsed directly here.
'
'  0xffffffffU is used as a marker for "infinity" in quantifiers.  Further,
'  _MAX_RE_QUANT_DIGITS limits the maximum number of digits that
'  will be accepted for a quantifier.
'
Private Sub ParseReToken(ByRef lexCtx As LexerContext, ByRef outToken As ReToken)
    Dim x As Long

    ' used only locally
    Dim i As Long, val1 As Long, val2 As Long, digits As Long, tmp As Long

    ' Todo: remove
    Dim slp As StartLengthPair

    Dim emptyReToken As ReToken ' effectively a constant -- zeroed out by default
    outToken = emptyReToken

    x = Advance(lexCtx)

    If x <= 32 Then GoTo L_any_or_EOF
    If x >= 126 Then GoTo L_any

    On x - 32 GoTo _
        L_any, L_any, L_any, L_036, L_any, L_any, L_any, _
        L_040, L_041, L_042, L_043, L_any, L_any, L_046, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_063, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_091, L_092, L_093, L_094, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_any, L_any, L_any, L_any, L_any, _
        L_any, L_any, L_any, L_123, L_124, L_125

    ' unreachable

L_any_or_EOF:
    If x = LEXER_ENDOFINPUT Then
        ' EOF
        outToken.t = RETOK_EOF
        Exit Sub
    End If
    ' Fallthrough for other characters

L_any:
    ' Pattern character
    outToken.t = RETOK_ATOM_CHAR
    outToken.num = x
    Exit Sub

L_036: ' $
    outToken.t = RETOK_ASSERT_END
    Exit Sub

L_040: ' (
    If lexCtx.currentCharacter <> UNICODE_QUESTION Then ' (
        outToken.t = RETOK_ATOM_START_CAPTURE_GROUP
        outToken.num = -1
        Exit Sub
    End If

    Advance lexCtx
    x = Advance(lexCtx)

    If x <= 32 Then GoTo G_any
    If x >= 63 Then GoTo G_any

    On x - 32 GoTo _
        G_033, G_any, G_any, G_any, G_any, G_any, G_any, _
        G_any, G_any, G_any, G_any, G_any, G_any, G_any, G_any, _
        G_any, G_any, G_any, G_any, G_any, G_any, G_any, G_any, _
        G_any, G_any, G_058, G_any, G_060, G_061, G_062

    ' unreachable
    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR

G_033: ' (?!
    outToken.t = RETOK_ASSERT_START_NEG_LOOKAHEAD
    Exit Sub

G_058: ' (?:
    outToken.t = RETOK_ATOM_START_NONCAPTURE_GROUP
    outToken.num = 0 ' no modifiers
    Exit Sub

G_060: ' (?<
    x = Advance(lexCtx)
    If x = UNICODE_EQUALS Then
        outToken.t = RETOK_ASSERT_START_POS_LOOKBEHIND
    ElseIf x = UNICODE_EXCLAMATION Then
        outToken.t = RETOK_ASSERT_START_NEG_LOOKBEHIND
    ElseIf IsIdentifierChar(x) Then
        With lexCtx
            val1 = .identifierTree.nEntries
            val2 = .iCurrent - 1
            Do
                x = Advance(lexCtx)
                If x = UNICODE_GT Then Exit Do
                ' Todo: Allow unicode escape sequences
                If Not IsIdentifierChar(x) Then Err.Raise REGEX_ERR_INVALID_IDENTIFIER
            Loop
            outToken.t = RETOK_ATOM_START_CAPTURE_GROUP
            With slp
                .start = val2: .Length = lexCtx.iCurrent - 1 - val2
            End With
            outToken.num = RedBlackFindOrInsert( _
                lexCtx.inputStr, _
                lexCtx.identifierTree, _
                slp _
            )
        End With
    Else
        Err.Raise REGEX_ERR_INVALID_REGEXP_GROUP
    End If
    Exit Sub

G_061: ' (?=
    outToken.t = RETOK_ASSERT_START_POS_LOOKAHEAD
    Exit Sub

G_062: ' (?>
    outToken.t = RETOK_ATOM_START_ATOMIC_GROUP
    outToken.num = 0 ' no modifiers
    Exit Sub

G_any: ' (?modifier
    tmp = 0
    Do
        If x = UNICODE_LC_I Then
            If tmp And MODIFIER_I_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or (MODIFIER_I_WRITE Or MODIFIER_I_ACTIVE)
        ElseIf x = UNICODE_LC_M Then
            If tmp And MODIFIER_M_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or (MODIFIER_M_WRITE Or MODIFIER_M_ACTIVE)
        ElseIf x = UNICODE_LC_S Then
            If tmp And MODIFIER_S_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or (MODIFIER_S_WRITE Or MODIFIER_S_ACTIVE)
        ElseIf x = UNICODE_MINUS Then
            Exit Do
        ElseIf x = UNICODE_COLON Then
            GoTo EndOfBoundedModifier
        ElseIf x = UNICODE_RPAREN Then
            GoTo EndOfUnboundedModifier
        Else
            Err.Raise REGEX_ERR_INVALID_MODIFIER
        End If

        x = Advance(lexCtx)
    Loop

    x = Advance(lexCtx) ' skip dash

    Do
        If x = UNICODE_LC_I Then
            If tmp And MODIFIER_I_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or MODIFIER_I_WRITE
        ElseIf x = UNICODE_LC_M Then
            If tmp And MODIFIER_M_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or MODIFIER_M_WRITE
        ElseIf x = UNICODE_LC_S Then
            If tmp And MODIFIER_S_WRITE Then Err.Raise REGEX_ERR_INVALID_MODIFIER
            tmp = tmp Or MODIFIER_S_WRITE
        ElseIf x = UNICODE_COLON Then
            GoTo EndOfBoundedModifier
        ElseIf x = UNICODE_RPAREN Then
            GoTo EndOfUnboundedModifier
        Else
            Err.Raise REGEX_ERR_INVALID_MODIFIER
        End If

        x = Advance(lexCtx)
    Loop

    ' unreachable
    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR

EndOfBoundedModifier:
    outToken.t = RETOK_ATOM_START_NONCAPTURE_GROUP
    outToken.num = tmp ' no modifiers
    Exit Sub

EndOfUnboundedModifier:
    outToken.t = RETOK_UNBOUNDED_MODIFIER
    outToken.num = tmp
    Exit Sub

L_041: ' )
    outToken.t = RETOK_ATOM_END
    Exit Sub

L_042: ' *
    With outToken
        .qmin = 0
        .qmax = RE_QUANTIFIER_INFINITE
        If lexCtx.currentCharacter = UNICODE_QUESTION Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_HUMBLE
        ElseIf lexCtx.currentCharacter = UNICODE_PLUS Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_POSSESSIVE
        Else
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_GREEDY
        End If
    End With
    Exit Sub

L_043: ' +
    With outToken
        .qmin = 1
        .qmax = RE_QUANTIFIER_INFINITE
        If lexCtx.currentCharacter = UNICODE_QUESTION Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_HUMBLE
        ElseIf lexCtx.currentCharacter = UNICODE_PLUS Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_POSSESSIVE
        Else
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_GREEDY
        End If
    End With
    Exit Sub

L_046: ' .
    outToken.t = RETOK_ATOM_PERIOD
    Exit Sub

L_063: ' ?
    With outToken
        .qmin = 0
        .qmax = 1
        If lexCtx.currentCharacter = UNICODE_QUESTION Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_HUMBLE
        ElseIf lexCtx.currentCharacter = UNICODE_PLUS Then
            Advance lexCtx
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_POSSESSIVE
        Else
            .t = RETOK_QUANTIFIER
            .quantifierType = QUANTIFIER_GREEDY
        End If
    End With
    Exit Sub

L_091: ' [
    ' To avoid creating a heavy intermediate value for the list of ranges,
    ' only the start token ('[' or '[^') is parsed here.  The regexp
    ' compiler parses the ranges itself.
    If lexCtx.currentCharacter = UNICODE_CARET Then
        Advance lexCtx
        outToken.t = RETOK_ATOM_START_CHARCLASS_INVERTED
    Else
        outToken.t = RETOK_ATOM_START_CHARCLASS
    End If
    Exit Sub

L_092: ' \
    ' The E5.1 specification does not seem to allow IdentifierPart characters
    ' to be used as identity escapes.  Unfortunately this includes '$', which
    ' cannot be escaped as '\$'; it needs to be escaped e.g. as '\u0024'.
    ' Many other implementations (including V8 and Rhino, for instance) do
    ' accept '\$' as a valid identity escape, which is quite pragmatic, and
    ' ES2015 Annex B relaxes the rules to allow these (and other) real world forms.
    '
    ' Here, we use a Perl-like convention:
    '   \<character> is an identity escape (= represents the character itself)
    '   unless the character is within [0-9A-Za-z];
    '   we hope that this will not require any breaking changes in the future.
    x = Advance(lexCtx)

    If x <= 47 Then GoTo IdentityEscape_or_EOF
    If x >= 123 Then GoTo IdentityEscape

    On x - 47 GoTo _
        E_Digit0, E_Digit, E_Digit, E_Digit, E_Digit, E_Digit, E_Digit, E_Digit, _
        E_Digit, E_Digit, IdentityEscape, IdentityEscape, IdentityEscape, IdentityEscape, IdentityEscape, IdentityEscape, _
        IdentityEscape, E_Invalid, E_066, E_Invalid, E_068, E_Invalid, E_Invalid, E_Invalid, _
        E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, _
        E_Invalid, E_Invalid, E_Invalid, E_083, E_Invalid, E_Invalid, E_Invalid, E_087, _
        E_Invalid, E_Invalid, E_Invalid, IdentityEscape, IdentityEscape, IdentityEscape, IdentityEscape, IdentityEscape, _
        IdentityEscape, E_Invalid, E_098, E_099, E_100, E_Invalid, E_102, E_Invalid, _
        E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_Invalid, E_110, E_Invalid, _
        E_Invalid, E_Invalid, E_114, E_115, E_116, E_117, E_118, E_119, _
        E_120, E_Invalid, E_Invalid

    ' unreachable
    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR

IdentityEscape_or_EOF:
    If x < 0 Then Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
    ' else fallthrough

IdentityEscape:
    outToken.num = x
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_Digit0: ' \0
    x = lexCtx.currentCharacter

    ' Reject a following digit without consuming the next character.
    If x >= UNICODE_0 And x <= UNICODE_9 Then Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
    outToken.num = 0
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_Digit: ' \1... to \9...
    val1 = 0
    i = 0
    Do
        ' We have to be careful here to make sure there will be no overflow.
        ' 2^31 - 1 backreferences is a bit ridiculous, though.
        If val1 > LONG_MAX_DIV_10 Then Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
        val1 = val1 * 10
        tmp = x - UNICODE_0
        If LONG_MAX - val1 < tmp Then Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
        val1 = val1 + tmp
        x = lexCtx.currentCharacter
        If x < UNICODE_0 Or x > UNICODE_9 Then Exit Do
        Advance lexCtx
        i = i + 1
    Loop
    outToken.t = RETOK_ATOM_BACKREFERENCE
    outToken.num = val1
    Exit Sub

E_066: ' \B
    outToken.t = RETOK_ASSERT_NOT_WORD_BOUNDARY
    Exit Sub

E_068: ' \D
    outToken.t = RETOK_ATOM_NOT_DIGIT
    Exit Sub

E_083: ' \S
    outToken.t = RETOK_ATOM_NOT_WHITE
    Exit Sub

E_087: ' \W
    outToken.t = RETOK_ATOM_NOT_WORD_CHAR
    Exit Sub

E_098: ' \b
    outToken.t = RETOK_ASSERT_WORD_BOUNDARY
    Exit Sub

E_099: ' \c
    x = Advance(lexCtx)
    If x < UNICODE_UC_A Then GoTo E_Invalid
    If x > UNICODE_LC_Z Then GoTo E_Invalid
    If x > UNICODE_UC_Z And x < UNICODE_LC_A Then GoTo E_Invalid
    ' subtract 64, for lowercase deliver corresponding uppercase value
    outToken.num = (x - 64) And &H1F&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_100: ' \d
    outToken.t = RETOK_ATOM_DIGIT
    Exit Sub

E_102: ' \f
    outToken.num = &HC&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_110: ' \n
    outToken.num = &HA&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_114: ' \r
    outToken.num = &HD&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_115: ' \s
    outToken.t = RETOK_ATOM_WHITE
    Exit Sub

E_116: ' \t
    outToken.num = &H9&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_117: ' \u
    ' Todo: What does the following mean?
    ' The token value is the Unicode codepoint without
    ' it being decode into surrogate pair characters
    ' here.  The \u{H+} is only allowed in Unicode mode
    ' which we don't support yet.
    outToken.num = LexerParseEscapeU(lexCtx)
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_118: ' \v
    outToken.num = &HB&
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_119: ' \w
    outToken.t = RETOK_ATOM_WORD_CHAR
    Exit Sub

E_120: ' \x
    outToken.num = LexerParseEscapeX(lexCtx)
    outToken.t = RETOK_ATOM_CHAR
    Exit Sub

E_Invalid:
    Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE

L_093: ' ]
L_125: ' }
    GoTo L_any

L_094: ' ^
    outToken.t = RETOK_ASSERT_START
    Exit Sub

L_123: ' {
    ' Production allows 'DecimalDigits', including leading zeroes
    val1 = 0
    val2 = RE_QUANTIFIER_INFINITE

    digits = 0

    Do
        x = Advance(lexCtx)
        If (x >= UNICODE_0) And (x <= UNICODE_9) Then
            digits = digits + 1
            ' Be careful to prevent overflow
            If val1 > LONG_MAX_DIV_10 Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER
            val1 = val1 * 10
            tmp = x - UNICODE_0
            If LONG_MAX - val1 < tmp Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER
            val1 = val1 + tmp
        ElseIf x = UNICODE_COMMA Then
            If val2 <> RE_QUANTIFIER_INFINITE Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER
            If lexCtx.currentCharacter = UNICODE_RCURLY Then
                ' form: { DecimalDigits , }, val1 = min count
                If digits = 0 Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER
                outToken.qmin = val1
                outToken.qmax = RE_QUANTIFIER_INFINITE
                Advance lexCtx
                Exit Do
            End If
            val2 = val1
            val1 = 0
            digits = 0 ' not strictly necessary because of lookahead '}' above
        ElseIf x = UNICODE_RCURLY Then
            If digits = 0 Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER
            If val2 <> RE_QUANTIFIER_INFINITE Then
                ' val2 = min count, val1 = max count
                outToken.qmin = val2
                outToken.qmax = val1
            Else
                ' val1 = count
                outToken.qmin = val1
                outToken.qmax = val1
            End If
            Exit Do
        Else
            Err.Raise REGEX_ERR_INVALID_QUANTIFIER
        End If
    Loop
    If lexCtx.currentCharacter = UNICODE_QUESTION Then
        outToken.quantifierType = QUANTIFIER_HUMBLE
        Advance lexCtx
    ElseIf lexCtx.currentCharacter = UNICODE_PLUS Then
        outToken.quantifierType = QUANTIFIER_POSSESSIVE
        Advance lexCtx
    Else
        outToken.quantifierType = QUANTIFIER_GREEDY
    End If
    outToken.t = RETOK_QUANTIFIER
    Exit Sub

L_124: ' |
    outToken.t = RETOK_DISJUNCTION
    Exit Sub
End Sub

'-------------------------------------------------------
' Sub: ParseReRanges
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'   outBuffer - see vba-regex
'   nranges - see vba-regex
'   ignoreCase - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ParseReRanges(lexCtx As LexerContext, ByRef outBuffer As ArrayBuffer, ByRef nranges As Long, ByVal ignoreCase As Boolean)
    Dim start As Long, ch As Long, x As Long, dash As Boolean, y As Long, bufferStart As Long

    bufferStart = outBuffer.Length

    ' start is -2 at the very beginning of the range expression,
    '   -1 when we have not seen a possible "start" character,
    '   and it equals the possible start character if we have seen one
    start = -2
    dash = False

    ' begin loop
ContinueLoop:
        x = Advance(lexCtx)

        If x < 0 Then Err.Raise REGEX_ERR_UNTERMINATED_CHARCLASS

        Select Case x
        Case UNICODE_RBRACKET: GoTo RngRBracket
        Case UNICODE_MINUS: GoTo RngMinus
        Case UNICODE_BACKSLASH: GoTo RngBackslash
        Case Else: ch = x: GoTo RngFinalizeLiteral ' character represents itself
        End Select

        ' unreachable
        Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR

RngRBracket:
        If start >= 0 Then
            RegexpGenerateRanges outBuffer, ignoreCase, start, start
            GoTo ExitLoop
        ElseIf start = -1 Then
            GoTo ExitLoop
        Else ' start = -2
            ' ] at the very beginning of a range expression is interpreted literally,
            '   since empty ranges are not permitted.
            '   This corresponds to what RE2 does.
            ch = x
        End If
        GoTo RngFinalizeLiteral

RngMinus:
        If start >= 0 Then
            If Not dash Then
                If lexCtx.currentCharacter <> UNICODE_RBRACKET Then
                    ' '-' as a range indicator
                    dash = True
                    GoTo ContinueLoop
                End If
            End If
        End If
        ' '-' verbatim
        ch = x
        GoTo RngFinalizeLiteral

RngBackslash:
        '
        '  The escapes are same as outside a character class, except that \b has a
        '  different meaning, and \B and backreferences are prohibited (see E5
        '  Section 15.10.2.19).  However, it's difficult to share code because we
        '  handle e.g. "\n" very differently: here we generate a single character
        '  range for it.
        '

        ' XXX: ES2015 surrogate pair handling.

        x = Advance(lexCtx)

        If x <= 47 Then GoTo RngIdentityEscape_or_EOF
        If x >= 123 Then GoTo RngIdentityEscape

        On x - 47 GoTo _
            RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, RngE_OctDigit, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngE_068, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngE_083, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngE_087, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngE_098, RngE_099, RngE_100, RngIdentityEscape, RngE_102, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngIdentityEscape, RngE_110, RngIdentityEscape, _
            RngIdentityEscape, RngIdentityEscape, RngE_114, RngE_115, RngE_116, RngE_117, RngE_118, RngE_119, _
            RngE_120, RngIdentityEscape, RngIdentityEscape

        ' unreachable
        Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR

RngIdentityEscape_or_EOF:
        If x < 0 Then Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
        ' else fallthrough
RngIdentityEscape:
        ' IdentityEscape: ES2015 Annex B allows almost all
        ' source characters here.
        ch = x
        GoTo RngFinalizeLiteral
RngE_OctDigit: ' \0... to \7... -> \0 or octal escape from \0 up to \377
        ch = LexerParseLegacyOctal(lexCtx, x)
        GoTo RngFinalizeLiteral
RngE_068: ' \D
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_NOTDIGIT_START, RANGE_TABLE_NOTDIGIT_LENGTH
        GoTo RngFinalizePredefined
RngE_083: ' \S
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_NOTWHITE_START, RANGE_TABLE_NOTWHITE_LENGTH
        GoTo RngFinalizePredefined
RngE_087: ' \W
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_NOTWORDCHAR_START, RANGE_TABLE_NOTWORDCHAR_LENGTH
        GoTo RngFinalizePredefined
RngE_098: ' \b
        ' Note: '\b' in char class is different than outside (assertion),
        ' '\B' is not allowed and is caught by the duk_unicode_is_identifier_part()
        ' check below.
        ch = &H8&
        GoTo RngFinalizeLiteral
RngE_099: ' \c
        x = Advance(lexCtx)
        If x < UNICODE_UC_A Then GoTo RngE_099_FailEscape
        If x > UNICODE_LC_Z Then GoTo RngE_099_FailEscape
        If x > UNICODE_UC_Z And x < UNICODE_LC_A Then GoTo RngE_099_FailEscape
        ' subtract 64, for lowercase deliver corresponding uppercase value
        ch = (x - 64) And &H1F&
        GoTo RngFinalizeLiteral
RngE_099_FailEscape: ' \cX with X not a letter
        Err.Raise REGEX_ERR_INVALID_REGEXP_ESCAPE
RngE_100: ' \d
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_DIGIT_START, RANGE_TABLE_DIGIT_LENGTH
        GoTo RngFinalizePredefined
RngE_102: ' \f
        ch = &HC&
        GoTo RngFinalizeLiteral
RngE_110: ' \n
        ch = &HA&
        GoTo RngFinalizeLiteral
RngE_114: ' \r
        ch = &HD&
        GoTo RngFinalizeLiteral
RngE_115: ' \s
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_WHITE_START, RANGE_TABLE_WHITE_LENGTH
        GoTo RngFinalizePredefined
RngE_116: ' \t
        ch = &H9&
        GoTo RngFinalizeLiteral
RngE_117: ' \u
        ch = LexerParseEscapeU(lexCtx)
        GoTo RngFinalizeLiteral
RngE_118: ' \v
        ch = &HB&
        GoTo RngFinalizeLiteral
RngE_119: ' \w
        EmitPredefinedRange outBuffer, StaticData, RANGE_TABLE_WORDCHAR_START, RANGE_TABLE_WORDCHAR_LENGTH
        GoTo RngFinalizePredefined
RngE_120: ' \x
        ch = LexerParseEscapeX(lexCtx)
        GoTo RngFinalizeLiteral

RngFinalizeLiteral:
        ' final part of loop body if parsed entity was a literal character
        If start >= 0 Then
            If dash Then
                If start > ch Then Err.Raise REGEX_ERR_INVALID_RANGE
                RegexpGenerateRanges outBuffer, ignoreCase, start, ch
                start = -1
                dash = 0
            Else
                RegexpGenerateRanges outBuffer, ignoreCase, start, start
                start = ch
                ' dash is already 0
            End If
        Else
            start = ch
        End If
        GoTo ContinueLoop

RngFinalizePredefined:
        ' final part of loop body if parsed entity was a predefined range such as \s

        ' multi-character sets not allowed as part of ranges, see
        ' E5 Section 15.10.2.15, abstract operation CharacterRange.
        '
        If start >= 0 Then
            If dash Then
                Err.Raise REGEX_ERR_INVALID_RANGE
            Else
                RegexpGenerateRanges outBuffer, ignoreCase, start, start
            End If
        End If
        start = -1
        ' dash is already 0
        GoTo ContinueLoop

    ' end loop

ExitLoop:
    If outBuffer.Length - 2 > bufferStart Then
        ' We have at least 2 intervals.
        HeapsortPairs outBuffer.Buffer, bufferStart, outBuffer.Length - 2
        outBuffer.Length = 2 + Unionize(outBuffer.Buffer, bufferStart, outBuffer.Length - 2)
    End If

    nranges = (outBuffer.Length - bufferStart) \ 2
End Sub

'-------------------------------------------------------
' Sub: HeapsortPairs
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ary - see vba-regex
'   b - see vba-regex
'   t - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' input: array of pairs [x0, y0, x1, y1, ..., x(n-1), y(n-1)]
'   sorts pairs by first entry, second entry irrelevant for order
Private Sub HeapsortPairs(ByRef ary() As Long, ByVal b As Long, ByVal t As Long)
    Dim bb As Long
    Dim parent As Long, child As Long
    Dim smallestValueX As Long, smallestValueY As Long, tmpX As Long, tmpY As Long

    ' build heap
    ' bb marks the next element to be added to the heap
    bb = t - 2
    Do Until bb < b
        child = bb
        Do Until child = t
            parent = child + 2 + 2 * ((t - child) \ 4)
            If ary(parent) <= ary(child) Then Exit Do
            tmpX = ary(parent): tmpY = ary(parent + 1)
            ary(parent) = ary(child): ary(parent + 1) = ary(child + 1)
            ary(child) = tmpX: ary(child + 1) = tmpY
            child = parent
        Loop
        bb = bb - 2
    Loop

    ' demount heap
    ' bb marks the lower end of the remaining heap
    bb = b
    Do While bb < t
        smallestValueX = ary(t): smallestValueY = ary(t + 1)

        parent = t
        Do
            child = parent - t + parent - 2

            ' if there are no children, we are finished
            If child < bb Then Exit Do

            ' if there are two children, prefer the one with the smaller value
            If child > bb Then child = child + 2 * (ary(child - 2) <= ary(child))

            ary(parent) = ary(child): ary(parent + 1) = ary(child + 1)
            parent = child
        Loop

        ' now position parent is free

        ' if parent <> bb, free bb rather than parent
        ' by swapping the values in parent and bb and repairing the heap bottom-up
        If parent > bb Then
            ary(parent) = ary(bb): ary(parent + 1) = ary(bb + 1)
            child = parent
            Do Until child = t
                parent = child + 2 + 2 * ((t - child) \ 4)
                If ary(parent) <= ary(child) Then Exit Do
                tmpX = ary(parent): tmpY = ary(parent + 1)
                ary(parent) = ary(child): ary(parent + 1) = ary(child + 1)
                ary(child) = tmpX: ary(child + 1) = tmpY
                child = parent
            Loop
        End If

        ' now position bb is free

        ary(bb) = smallestValueX: ary(bb + 1) = smallestValueY
        bb = bb + 2
    Loop
End Sub

'-------------------------------------------------------
' Function: Unionize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ary - see vba-regex
'   b - see vba-regex
'   t - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' assert: t > b
' return: index of first element of last pair
Private Function Unionize(ByRef ary() As Long, ByVal b As Long, ByVal t As Long) As Long
    Dim i As Long, j As Long, lower As Long, upper As Long, nextLower As Long, nextUpper As Long

    lower = ary(b): upper = ary(b + 1)
    j = b
    For i = b + 2 To t Step 2
        nextLower = ary(i): nextUpper = ary(i + 1)
        If nextLower <= upper + 1 Then
            If nextUpper > upper Then upper = nextUpper
        Else
            ary(j) = lower: j = j + 1: ary(j) = upper: j = j + 1
            lower = nextLower: upper = nextUpper
        End If
    Next
    ary(j) = lower: ary(j + 1) = upper
    Unionize = j
End Function

'-------------------------------------------------------
' Function: LexerParseEscapeX
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Parse a Unicode escape of the form \xHH.
Private Function LexerParseEscapeX(ByRef lexCtx As LexerContext) As Long
    Dim dig As Long, escval As Long, x As Long

    x = Advance(lexCtx)
    dig = HexvalValidate(x)
    If dig < 0 Then GoTo FailEscape
    escval = dig

    x = Advance(lexCtx)
    dig = HexvalValidate(x)
    If dig < 0 Then GoTo FailEscape
    escval = escval * 16 + dig

    LexerParseEscapeX = escval
    Exit Function

FailEscape:
    Err.Raise REGEX_ERR_INVALID_ESCAPE
End Function

'-------------------------------------------------------
' Function: LexerParseEscapeU
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Parse a Unicode escape of the form \uHHHH, or \u{H+}.
Private Function LexerParseEscapeU(ByRef lexCtx As LexerContext) As Long
    Dim dig As Long, escval As Long, x As Long

    If lexCtx.currentCharacter = UNICODE_LCURLY Then
        Advance lexCtx

        escval = 0
        x = Advance(lexCtx)
        If x = UNICODE_RCURLY Then GoTo FailEscape ' Empty escape \u{}
        Do
            dig = HexvalValidate(x)
            If dig < 0 Then GoTo FailEscape
            If escval > &H10FFF Then GoTo FailEscape
            escval = escval * 16 + dig

            x = Advance(lexCtx)
        Loop Until x = UNICODE_RCURLY
        LexerParseEscapeU = escval
    Else
        dig = HexvalValidate(Advance(lexCtx))
        If dig < 0 Then GoTo FailEscape
        escval = dig

        dig = HexvalValidate(Advance(lexCtx))
        If dig < 0 Then GoTo FailEscape
        escval = escval * 16 + dig

        dig = HexvalValidate(Advance(lexCtx))
        If dig < 0 Then GoTo FailEscape
        escval = escval * 16 + dig

        dig = HexvalValidate(Advance(lexCtx))
        If dig < 0 Then GoTo FailEscape
        escval = escval * 16 + dig

        LexerParseEscapeU = escval
    End If
    Exit Function

FailEscape:
    Err.Raise REGEX_ERR_INVALID_ESCAPE
End Function

'-------------------------------------------------------
' Function: HexvalValidate
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ch - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' If ch is a hex digit, return its value.
' If ch is not a hex digit, return -1.
Private Function HexvalValidate(ByVal ch As Long) As Long
    Const HEX_DELTA_L As Long = UNICODE_LC_A - 10
    Const HEX_DELTA_U As Long = UNICODE_UC_A - 10

    HexvalValidate = -1
    If ch <= UNICODE_UC_F Then
        If ch <= UNICODE_9 Then
            If ch >= UNICODE_0 Then HexvalValidate = ch - UNICODE_0
        Else
            If ch >= UNICODE_UC_A Then HexvalValidate = ch - HEX_DELTA_U
        End If
    Else
        If ch <= UNICODE_LC_F Then
            If ch >= UNICODE_LC_A Then HexvalValidate = ch - HEX_DELTA_L
        End If
    End If
End Function

'-------------------------------------------------------
' Function: LexerParseLegacyOctal
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'   x - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Parse legacy octal escape of the form \N{1,3}, e.g. \0, \5, \0377.  Maximum
' allowed value is \0377 (U+00FF), longest match is used.  Used for both string
' RegExp octal escape parsing.
' x is the first digit, which must have already been validated to be in [0-7] by the caller.
'
Private Function LexerParseLegacyOctal(ByRef lexCtx As LexerContext, ByVal x As Long) As Long
    Dim cp As Long, tmp As Long, i As Long

    cp = x - UNICODE_0

    tmp = lexCtx.currentCharacter
    If tmp < UNICODE_0 Then GoTo ExitFunction
    If tmp > UNICODE_7 Then GoTo ExitFunction

    cp = cp * 8 + (tmp - UNICODE_0)
    Advance lexCtx

    If cp > 31 Then GoTo ExitFunction

    tmp = lexCtx.currentCharacter
    If tmp < UNICODE_0 Then GoTo ExitFunction
    If tmp > UNICODE_7 Then GoTo ExitFunction

    cp = cp * 8 + (tmp - UNICODE_0)
    Advance lexCtx

ExitFunction:
    LexerParseLegacyOctal = cp
End Function

'-------------------------------------------------------
' Function: IsIdentifierChar
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   c - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function IsIdentifierChar(ByVal c As Long) As Boolean
    ' Todo: Temporary Hack.
    IsIdentifierChar = ((c >= AscW("A")) And (c <= AscW("Z"))) Or ((c >= AscW("a")) And (c <= AscW("z")))
End Function

'-------------------------------------------------------
' Function: Advance
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lexCtx - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function Advance(ByRef lexCtx As LexerContext) As Long
    Dim lower As Long, upper As Long

    With lexCtx
        Advance = .currentCharacter
        If .currentCharacter = LEXER_ENDOFINPUT Then Exit Function
        If .iCurrent = .iEnd Then
            .currentCharacter = LEXER_ENDOFINPUT
        Else
            .iCurrent = .iCurrent + 1
            .currentCharacter = AscW(Mid$(.inputStr, .iCurrent, 1)) And &HFFFF&
        End If
    End With
End Function

'-------------------------------------------------------
' Sub: Compile
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outBytecode - see vba-regex
'   s - see vba-regex
'   caseInsensitive - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexCompiler ----
Private Sub Compile(ByRef outBytecode() As Long, ByRef s As String, Optional ByVal caseInsensitive As Boolean = False)
    Dim lex As LexerContext
    Dim ast As ArrayBuffer

    If Not UnicodeInitialized Then UnicodeInitialize
    If Not RangeTablesInitialized Then RangeTablesInitialize

    Initialize lex, s
    Parse lex, caseInsensitive, ast
    AstToBytecode ast, lex.identifierTree, caseInsensitive, outBytecode
End Sub

'-------------------------------------------------------
' Sub: PerformPotentialConcat
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ast - see vba-regex
'   potentialConcat2 - see vba-regex
'   potentialConcat1 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub PerformPotentialConcat( _
    ByRef ast As ArrayBuffer, ByRef potentialConcat2 As Long, ByRef potentialConcat1 As Long _
)
    Dim tmp As Long, b1 As Long, b2 As Long
    If potentialConcat2 = -1 Then Exit Sub

    Select Case ast.Buffer(potentialConcat2)
    Case AST_CHAR: b2 = 1
    Case AST_STRING: b2 = 2
    Case AST_EMPTY: b2 = 3
    Case AST_CHAR_CONCAT: b2 = 4
    Case AST_STRING_CONCAT: b2 = 5
    Case Else: b2 = 0
    End Select

    Select Case ast.Buffer(potentialConcat1)
    Case AST_CHAR: b1 = 1
    Case AST_STRING: b1 = 2
    Case AST_EMPTY: b1 = 3
    Case Else: b1 = 0
    End Select

    On 4 * b2 + b1 GoTo _
                   L_X_CHAR, L_GENERAL, L_X_EMPTY, _
        L_GENERAL, L_CHAR_CHAR, L_GENERAL, L_X_EMPTY, _
        L_GENERAL, L_STRING_CHAR, L_GENERAL, L_X_EMPTY, _
        L_EMPTY_X, L_EMPTY_X, L_EMPTY_X, L_X_EMPTY, _
        L_GENERAL, L_CHAR_CONCAT_CHAR, L_GENERAL, L_X_EMPTY, _
        L_GENERAL, L_STRING_CONCAT_CHAR, L_GENERAL, L_X_EMPTY

    ' Fallthrough for 0

L_GENERAL:
    tmp = ast.Length
    AppendThree ast, AST_CONCAT, _
        potentialConcat2, potentialConcat1
    potentialConcat2 = -1
    potentialConcat1 = tmp
    Exit Sub

L_X_CHAR:
    If potentialConcat1 <> ast.Length - 2 Then
        tmp = ast.Length
        AppendThree ast, AST_CHAR_CONCAT, _
            potentialConcat2, ast.Buffer(potentialConcat1 + 1)
        potentialConcat2 = -1
        potentialConcat1 = tmp
        Exit Sub
    Else
        AppendLong ast, ast.Buffer(potentialConcat1 + 1)
        ast.Buffer(potentialConcat1) = AST_CHAR_CONCAT
        ast.Buffer(potentialConcat1 + 1) = potentialConcat2
        potentialConcat2 = -1
        Exit Sub
    End If

L_X_EMPTY:
    If ast.Length = potentialConcat1 + 1 Then ast.Length = potentialConcat1
    potentialConcat1 = potentialConcat2
    potentialConcat2 = -1
    Exit Sub

L_CHAR_CHAR:
    If potentialConcat1 - 2 <> potentialConcat2 Then GoTo L_GENERAL
    ast.Buffer(potentialConcat2 + 2) = ast.Buffer(potentialConcat2 + 1)
    ast.Buffer(potentialConcat2 + 3) = ast.Buffer(potentialConcat1 + 1)
    ast.Buffer(potentialConcat2) = AST_STRING
    ast.Buffer(potentialConcat2 + 1) = 2
    potentialConcat1 = potentialConcat2
    potentialConcat2 = -1
    Exit Sub

L_STRING_CHAR:
    tmp = ast.Buffer(potentialConcat2 + 1) ' string length
    If potentialConcat1 - tmp - 2 <> potentialConcat2 Then _
        GoTo L_GENERAL
    If ast.Length = potentialConcat1 + 2 Then ast.Length = potentialConcat1 + 1
    ast.Buffer(potentialConcat2 + 1) = tmp + 1  ' increment string length
    ast.Buffer(potentialConcat1) = ast.Buffer(potentialConcat1 + 1) ' move character
    potentialConcat1 = potentialConcat2
    potentialConcat2 = -1
    Exit Sub

L_EMPTY_X:
    potentialConcat2 = -1
    Exit Sub

L_CHAR_CONCAT_CHAR:
    If potentialConcat1 - 3 <> potentialConcat2 Then GoTo L_GENERAL
    ast.Buffer(potentialConcat2) = AST_STRING_CONCAT
    ast.Buffer(potentialConcat2 + 3) = ast.Buffer(potentialConcat2 + 2)
    ast.Buffer(potentialConcat2 + 2) = 2
    potentialConcat1 = potentialConcat2
    potentialConcat2 = -1
    Exit Sub

L_STRING_CONCAT_CHAR:
    tmp = ast.Buffer(potentialConcat2 + 2) ' string length
    If potentialConcat1 - tmp - 3 <> potentialConcat2 Then _
        GoTo L_GENERAL
    If ast.Length = potentialConcat1 + 2 Then ast.Length = potentialConcat1 + 1
    ast.Buffer(potentialConcat2 + 2) = tmp + 1  ' increment string length
    ast.Buffer(potentialConcat1) = ast.Buffer(potentialConcat1 + 1) ' move character
    potentialConcat1 = potentialConcat2
    potentialConcat2 = -1
    Exit Sub
End Sub

'-------------------------------------------------------
' Function: CloseGroups
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   ast - see vba-regex
'   parseStack - see vba-regex
'   pendingDisjunction - see vba-regex
'   currentDisjunction - see vba-regex
'   potentialConcat2 - see vba-regex
'   potentialConcat1 - see vba-regex
'   modifierMask - see vba-regex
'   spilloverWriteMask - see vba-regex
'   whatToHandle - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' implicit groups are removed from the stack, explicit groups are left on the stack
' returns: stack frame type of last stack frame that was considered
' spilloverWriteMask is an output parameter, contains all WRITE bits that were present in the removed frames
Private Function CloseGroups( _
    ByRef ast As ArrayBuffer, _
    ByRef parseStack As ArrayBuffer, _
    ByRef pendingDisjunction As Long, _
    ByRef currentDisjunction As Long, _
    ByRef potentialConcat2 As Long, _
    ByRef potentialConcat1 As Long, _
    ByRef modifierMask As Long, _
    ByRef spilloverWriteMask As Long, _
    ByVal whatToHandle As Long _
) As Long
    Dim currentAstNode As Long ' local helper variable
    Dim stackFrameType As Long
    Dim modifierEntry As Long, modifierEntryWriteMask As Long, accumulatedWriteMask As Long

    CloseGroups = PSF_NONE
    spilloverWriteMask = 0

    Do
        If potentialConcat1 = -1 Then
            currentAstNode = ast.Length
            AppendLong ast, AST_EMPTY
            potentialConcat1 = currentAstNode
        Else
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
        End If

        With parseStack
            If .Length = 0 Then Exit Function

            stackFrameType = .Buffer(.Length - 1)
            If stackFrameType > whatToHandle Then Exit Function
            CloseGroups = stackFrameType

            ' Close pending disjunction, if there is one
            If pendingDisjunction <> -1 Then
                ast.Buffer(pendingDisjunction + 2) = potentialConcat1
                potentialConcat1 = currentDisjunction
            End If

            ' Pop stack frame and restore variables
            With parseStack
                pendingDisjunction = .Buffer(.Length - 4)
                currentDisjunction = .Buffer(.Length - 3)
                potentialConcat2 = .Buffer(.Length - 2)
            End With

            If stackFrameType <= PSF_MAX_WITH_MODIFIERS Then
                modifierEntry = .Buffer(.Length - 5)
                If modifierEntry <> 0 Then ' the group has modifiers
                    modifierEntryWriteMask = modifierEntry And MODIFIER_WRITE_MASK
                    currentAstNode = ast.Length
                    AppendThree ast, AST_MODIFIER_SCOPE, potentialConcat1, _
                        modifierEntryWriteMask _
                            Or _
                        modifierEntryWriteMask * 2 And modifierMask
                    potentialConcat1 = currentAstNode
                    modifierMask = modifierMask Xor (modifierEntry And MODIFIER_ACTIVE_MASK)
                    spilloverWriteMask = spilloverWriteMask Or modifierEntryWriteMask
                End If
            End If

            ' Stop at explicit group; explicit groups are never popped from the stack.
            ' There is no spillover from explicit groups, hence we can exit the function.
            If stackFrameType >= PSF_MIN_EXPLICIT Then Exit Function

            .Length = .Length - 5
        End With
    Loop
End Function

'-------------------------------------------------------
' Sub: Parse
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   lex - see vba-regex
'   caseInsensitive - see vba-regex
'   ast - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub Parse(ByRef lex As LexerContext, ByVal caseInsensitive As Boolean, ByRef ast As ArrayBuffer)
    ' carry information througout the function
    Dim currToken As ReToken
    Dim parseStack As ArrayBuffer
    Dim modifierMask As Long
    Dim potentialConcat2 As Long, potentialConcat1 As Long, pendingDisjunction As Long, currentDisjunction As Long
    Dim nCaptures As Long

    ' only locally used
    Dim currentAstNode As Long, spilloverWriteMask As Long
    Dim tmp As Long, i As Long, qmin As Long, qmax As Long, n1 As Long, n2 As Long

    nCaptures = 0

    pendingDisjunction = -1
    potentialConcat2 = -1
    potentialConcat1 = -1
    currentDisjunction = -1
    modifierMask = MODIFIER_I_ACTIVE And caseInsensitive

    AppendLong ast, 0 ' first word will be index of the root node, to be patched in the end

    Do
ContinueLoop:
        ParseReToken lex, currToken

        Select Case currToken.t
        Case RETOK_DISJUNCTION
            n2 = modifierMask ' save modifier mask for later

            CloseGroups ast, parseStack, pendingDisjunction, currentDisjunction, potentialConcat2, potentialConcat1, _
                modifierMask, spilloverWriteMask, HANDLE_IMPLICIT_LOCAL

            currentAstNode = ast.Length
            AppendThree ast, AST_DISJ, potentialConcat1, -1
            potentialConcat1 = -1

            If pendingDisjunction <> -1 Then
                ast.Buffer(pendingDisjunction + 2) = currentAstNode
            Else
                currentDisjunction = currentAstNode
            End If

            pendingDisjunction = currentAstNode

            If spilloverWriteMask Then
                ' Create a modifier scope
                ' See comment in Case RETOK_ATOM_START_NONCAPTURE_GROUP, RETOK_UNBOUNDED_MODIFIER for a description.
                ' Remember: n2 is the modifier mask at the end of the last alternative.
                ' Hence the following n1 is that ACTIVE part of the xor difference between n2 and the new modifierMask
                '   that spills over.
                n1 = spilloverWriteMask * 2 And (n2 Xor modifierMask)
                ' We push this xor difference as well as the WRITE part of the spillover.
                AppendFive parseStack, _
                    spilloverWriteMask Or n1, _
                    pendingDisjunction, currentDisjunction, potentialConcat1, _
                    PSF_MODSCOPE_SPANNING

                ' We apply the spillover to the modifierMask.
                modifierMask = modifierMask Xor n1
                pendingDisjunction = -1
                potentialConcat2 = -1
                potentialConcat1 = -1
                currentDisjunction = -1
            End If

        Case RETOK_QUANTIFIER
            If potentialConcat1 = -1 Then Err.Raise REGEX_ERR_INVALID_QUANTIFIER_NO_ATOM

            qmin = currToken.qmin
            qmax = currToken.qmax

            If qmin > qmax Then
                currentAstNode = ast.Length
                AppendLong ast, AST_FAIL
                potentialConcat1 = currentAstNode
                GoTo ContinueLoop
            End If

            If qmin = 0 Then
                n1 = -1
            ElseIf currToken.quantifierType = TokenQuantifierType.QUANTIFIER_POSSESSIVE Then
                currentAstNode = ast.Length
                AppendThree ast, AST_REPEAT_EXACTLY_POSSESSIVE, potentialConcat1, qmin
                n1 = currentAstNode
            ElseIf qmin = 1 Then
                n1 = potentialConcat1
            ElseIf qmin > 1 Then
                currentAstNode = ast.Length
                AppendThree ast, AST_REPEAT_EXACTLY, potentialConcat1, qmin
                n1 = currentAstNode
            Else
                Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR
            End If

            If qmax = RE_QUANTIFIER_INFINITE Then
                Select Case currToken.quantifierType
                Case TokenQuantifierType.QUANTIFIER_GREEDY
                    tmp = AST_STAR_GREEDY
                Case TokenQuantifierType.QUANTIFIER_HUMBLE
                    tmp = AST_STAR_HUMBLE
                Case TokenQuantifierType.QUANTIFIER_POSSESSIVE
                    tmp = AST_STAR_POSSESSIVE
                End Select
                currentAstNode = ast.Length
                AppendTwo ast, tmp, potentialConcat1
                n2 = currentAstNode
            ElseIf qmax - qmin = 1 Then
                Select Case currToken.quantifierType
                Case TokenQuantifierType.QUANTIFIER_GREEDY
                    tmp = AST_ZEROONE_GREEDY
                Case TokenQuantifierType.QUANTIFIER_HUMBLE
                    tmp = AST_ZEROONE_HUMBLE
                Case TokenQuantifierType.QUANTIFIER_POSSESSIVE
                    tmp = AST_ZEROONE_POSSESSIVE
                End Select
                currentAstNode = ast.Length
                AppendTwo ast, tmp, potentialConcat1
                n2 = currentAstNode
            ElseIf qmax - qmin > 1 Then
                Select Case currToken.quantifierType
                Case TokenQuantifierType.QUANTIFIER_GREEDY
                    tmp = AST_REPEAT_MAX_GREEDY
                Case TokenQuantifierType.QUANTIFIER_HUMBLE
                    tmp = AST_REPEAT_MAX_HUMBLE
                Case TokenQuantifierType.QUANTIFIER_POSSESSIVE
                    tmp = AST_REPEAT_MAX_POSSESSIVE
                End Select
                currentAstNode = ast.Length
                AppendThree ast, tmp, potentialConcat1, qmax - qmin
                n2 = currentAstNode
            ElseIf qmax = qmin Then
                n2 = -1
            Else
                Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR
            End If

            If n1 = -1 Then
                If n2 = -1 Then
                    currentAstNode = ast.Length
                    AppendLong ast, AST_EMPTY
                    potentialConcat1 = currentAstNode
                Else
                    potentialConcat1 = n2
                End If
            Else
                If n2 = -1 Then
                    potentialConcat1 = n1
                Else
                    ' This is the only place where our AST becomes a DAG, in that the
                    ' n1 effectively has two parents. In the long run, we should
                    ' somehow mark the node, in order to enable optimizing the DAG.
                    ' For now, the only optimization we are doing is concatenation
                    ' of AST_STRING, AST_CHAR and AST_EMPTY nodes. Since n2 never
                    ' is such a node and n1 is shielded by the AST_CONCAT node, we
                    ' are fine for now.
                    currentAstNode = ast.Length
                    AppendThree ast, AST_CONCAT, n1, n2
                    potentialConcat1 = currentAstNode
                End If
            End If

        Case RETOK_ATOM_START_CAPTURE_GROUP
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            nCaptures = nCaptures + 1
            AppendFive parseStack, _
                currToken.num, pendingDisjunction, currentDisjunction, potentialConcat1, _
                nCaptures

            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

        Case RETOK_ATOM_START_ATOMIC_GROUP
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            AppendFive parseStack, _
                0, pendingDisjunction, currentDisjunction, potentialConcat1, PSF_ATOMIC
            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

        Case RETOK_ATOM_START_NONCAPTURE_GROUP, RETOK_UNBOUNDED_MODIFIER
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            ' n1 is being used to temporarily store the new modifierMask.
            ' Effectively, we set
            '   n1[x_ACTIVE] := currentToken.num[x_WRITE] ? currentToken.num[x_ACTIVE] : modifierMask[x_ACTIVE].
            ' We make use of the fact that for b1, b2, b3 in {0, 1},
            '   b1 ? b2 : b3   is equivalent to   b3 xor [b1 and (b2 xor b3)].
            '
            ' Note that modifierMask[x_WRITE] = 0, i.e. (modifierMask and MODIFIER_WRITE_MASK) = 0, and that
            ' the same holds for n1 after the assignment.
            n1 = modifierMask Xor _
                (((currToken.num And MODIFIER_WRITE_MASK) * 2) And (currToken.num Xor modifierMask))

            ' Since modifierMask uses only ACTIVE bit positions (and no WRITE bit positions),
            '   i.e. since (modifierMask and MODIFIER_WRITE_MASK) = 0,
            '   the WRITE bit positions are free for storing the WRITE bits of currToken.num on the stack.
            ' In the ACTIVE bit positions, we store the xor difference between the the old and the new
            '   modifier mask (i.e. the difference between modifierMask and n1).
            ' When popping from the stack, we will be able to restore the ACTIVE bits of currToken.num from
            '   the new modifierMask together with the WRITE bits popped from the stack.
            AppendFive parseStack, _
                (currToken.num And MODIFIER_WRITE_MASK) Or (modifierMask Xor n1), _
                pendingDisjunction, currentDisjunction, potentialConcat1, _
                IIf(currToken.t = RETOK_ATOM_START_NONCAPTURE_GROUP, PSF_NONCAPTURE, PSF_MODSCOPE_LOCAL)

            modifierMask = n1
            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

         Case RETOK_ASSERT_START_POS_LOOKAHEAD
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            AppendFive parseStack, _
                -1, pendingDisjunction, currentDisjunction, potentialConcat1, _
                -AST_ASSERT_POS_LOOKAHEAD

            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

        Case RETOK_ASSERT_START_NEG_LOOKAHEAD
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            AppendFive parseStack, _
                -1, pendingDisjunction, currentDisjunction, potentialConcat1, _
                -AST_ASSERT_NEG_LOOKAHEAD

            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

         Case RETOK_ASSERT_START_POS_LOOKBEHIND
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            AppendFive parseStack, _
                -1, pendingDisjunction, currentDisjunction, potentialConcat1, _
                -AST_ASSERT_POS_LOOKBEHIND

            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

        Case RETOK_ASSERT_START_NEG_LOOKBEHIND
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            AppendFive parseStack, _
                -1, pendingDisjunction, currentDisjunction, potentialConcat1, _
                -AST_ASSERT_NEG_LOOKBEHIND

            pendingDisjunction = -1
            potentialConcat2 = -1
            potentialConcat1 = -1
            currentDisjunction = -1

        Case RETOK_ATOM_END
            tmp = CloseGroups(ast, parseStack, pendingDisjunction, currentDisjunction, _
                potentialConcat2, potentialConcat1, modifierMask, 0, HANDLE_UP_TO_EXPLICIT)

            If tmp < PSF_MIN_EXPLICIT Then
                Err.Raise REGEX_ERR_UNEXPECTED_CLOSING_PAREN
            ElseIf tmp > 0 Then ' capture group
                n1 = parseStack.Buffer(parseStack.Length - 5)
                If n1 <> -1 Then
                    currentAstNode = ast.Length
                    AppendFour ast, AST_NAMED, potentialConcat1, n1, tmp
                    potentialConcat1 = currentAstNode
                End If
                currentAstNode = ast.Length
                AppendThree ast, AST_CAPTURE, potentialConcat1, tmp
                potentialConcat1 = currentAstNode
            ElseIf tmp = PSF_NONCAPTURE Then ' non-capture group
                ' nothing to do
            ElseIf tmp = PSF_ATOMIC Then ' atomic group
                currentAstNode = ast.Length
                AppendThree ast, AST_REPEAT_EXACTLY_POSSESSIVE, potentialConcat1, 1
                potentialConcat1 = currentAstNode
            Else ' lookahead or lookbehind
                currentAstNode = ast.Length
                AppendTwo ast, -tmp, potentialConcat1
                potentialConcat1 = currentAstNode
            End If
            parseStack.Length = parseStack.Length - 5 ' pop stack frame

        Case RETOK_ATOM_CHAR
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1

            currentAstNode = ast.Length
            tmp = currToken.num
            If modifierMask And MODIFIER_I_ACTIVE Then
                tmp = ReCanonicalizeChar(tmp)
            End If
            AppendTwo ast, AST_CHAR, tmp

            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_PERIOD
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendLong ast, AST_PERIOD
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_BACKREFERENCE
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendTwo ast, AST_BACKREFERENCE, currToken.num
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ASSERT_START
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendLong ast, AST_ASSERT_START
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ASSERT_END
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendLong ast, AST_ASSERT_END
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_START_CHARCLASS, RETOK_ATOM_START_CHARCLASS_INVERTED
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            If currToken.t = RETOK_ATOM_START_CHARCLASS Then
                AppendTwo ast, AST_RANGES, 0
            Else
                AppendTwo ast, AST_INVRANGES, 0
            End If

            tmp = 0 ' unnecessary, tmp is an output parameter indicating the number of ranges
            ' Todo: Remove that parameter from ParseReRanges -- we can calculate it by comparing
            '   old and new buffer length.
            ParseReRanges lex, ast, tmp, (modifierMask And MODIFIER_I_ACTIVE) <> 0

            ' patch range count
            ast.Buffer(currentAstNode + 1) = tmp

            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ASSERT_WORD_BOUNDARY
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendLong ast, AST_ASSERT_WORD_BOUNDARY
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ASSERT_NOT_WORD_BOUNDARY
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendLong ast, AST_ASSERT_NOT_WORD_BOUNDARY
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_DIGIT
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_DIGIT_START, RANGE_TABLE_DIGIT_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_NOT_DIGIT
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_NOTDIGIT_START, RANGE_TABLE_NOTDIGIT_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_WHITE
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_WHITE_START, RANGE_TABLE_WHITE_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_NOT_WHITE
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_NOTWHITE_START, RANGE_TABLE_NOTWHITE_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_WORD_CHAR
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_WORDCHAR_START, RANGE_TABLE_WORDCHAR_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_ATOM_NOT_WORD_CHAR
            PerformPotentialConcat ast, potentialConcat2, potentialConcat1
            currentAstNode = ast.Length
            AppendPrefixedPairsArray ast, AST_RANGES, StaticData, _
                RANGE_TABLE_NOTWORDCHAR_START, RANGE_TABLE_NOTWORDCHAR_LENGTH
            potentialConcat2 = potentialConcat1: potentialConcat1 = currentAstNode

        Case RETOK_EOF
            CloseGroups ast, parseStack, pendingDisjunction, currentDisjunction, potentialConcat2, potentialConcat1, _
                modifierMask, 0, HANDLE_IMPLICIT

            If Not parseStack.Length = 0 Then Err.Raise REGEX_ERR_UNEXPECTED_END_OF_PATTERN

            ' Close disjunction
            If pendingDisjunction = -1 Then
                currentDisjunction = potentialConcat1
            Else
                ast.Buffer(pendingDisjunction + 2) = potentialConcat1
            End If

            currentAstNode = ast.Length
            AppendThree ast, AST_CAPTURE, currentDisjunction, 0
            ast.Buffer(0) = currentAstNode ' patch index of root node into the first word

            Exit Do
        Case Else
            Err.Raise REGEX_ERR_UNEXPECTED_REGEXP_TOKEN
        End Select
    Loop
End Sub

'-------------------------------------------------------
' Sub: InitializeInputBuffer
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputBuffer - see vba-regex
'   inputStr - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexMatcherCommon ----
Private Sub InitializeInputBuffer(ByRef inputBuffer As InputBufferTy, ByRef inputStr As String)
    With inputBuffer
        .Length = Len(inputStr)
        .windowStart = 0: .windowEnd = 0
        .Capacity = INPUT_BUFFER_INITIAL_BYTES
        Erase .bytes
    End With
End Sub

'-------------------------------------------------------
' Sub: RefillInputBuffer
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputBuffer - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   spDelta - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' The source stays with the caller and must remain unchanged during a match.
' Copy chunks as raw UTF-16 bytes; StrConv would change the encoding. A backward
' miss grows by at least 1.4 and covers the distance back from the old window's
' end, capped independently for each reader. Using that end conservatively
' includes the last read position without recording every individual read.
Private Sub RefillInputBuffer(ByRef inputBuffer As InputBufferTy, ByRef inputStr As String, ByVal sp As Long, ByVal spDelta As Long)
    Dim n As Long, required As Long, backwardMiss As Boolean
    With inputBuffer
        If sp < 0 Or sp >= .Length Then Exit Sub
        backwardMiss = sp < .windowStart
        If backwardMiss Then
            .Capacity = ((.Capacity * 7 + 4) \ 5 + 1) And Not 1&
            ' Include the requested position and one preceding assertion char.
            If .windowEnd - sp >= INPUT_BUFFER_MAX_BYTES \ 2 Then
                required = INPUT_BUFFER_MAX_BYTES
            Else
                required = 2 * (.windowEnd - sp + 1)
            End If
            If .Capacity < required Then .Capacity = required
            If .Capacity > INPUT_BUFFER_MAX_BYTES Then .Capacity = INPUT_BUFFER_MAX_BYTES
        End If
        n = .Capacity \ 2
        If backwardMiss And .windowEnd - sp < n Then
            ' Retain the previous read region as well as the backward target.
            .windowStart = .windowEnd - n
            If .windowStart < 0 Then .windowStart = 0
        ElseIf backwardMiss Or spDelta < 0 Then
            ' Leave one following character available for reverse assertions.
            .windowEnd = sp + 1
            If .windowEnd < .Length Then .windowEnd = .windowEnd + 1
            .windowStart = .windowEnd - n
            If .windowStart < 0 Then .windowStart = 0
        Else
            ' Keep the preceding character, including across chunk boundaries.
            .windowStart = sp - 1
            If .windowStart > .Length - n Then .windowStart = .Length - n
            If .windowStart < 0 Then .windowStart = 0
            .windowEnd = .windowStart + n
            If .windowEnd > .Length Then .windowEnd = .Length
        End If
        .bytes = Mid$(inputStr, .windowStart + 1, .windowEnd - .windowStart)
    End With
End Sub

'-------------------------------------------------------
' Function: GetBufferCharCode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputBuffer - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   spDelta - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetBufferCharCode(ByRef inputBuffer As InputBufferTy, ByRef inputStr As String, ByRef sp As Long, ByVal spDelta As Long) As Long
    Dim byteOffset As Long
    If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then
        If sp < 0 Or sp >= inputBuffer.Length Then
            GetBufferCharCode = MATCHER_ENDOFINPUT
            Exit Function
        End If
        RefillInputBuffer inputBuffer, inputStr, sp, spDelta
    End If
    byteOffset = (sp - inputBuffer.windowStart) * 2
    GetBufferCharCode = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
    sp = sp + spDelta
End Function

'-------------------------------------------------------
' Function: PeekBufferCharCode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputBuffer - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   spDelta - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function PeekBufferCharCode(ByRef inputBuffer As InputBufferTy, ByRef inputStr As String, ByVal sp As Long, Optional ByVal spDelta As Long = 1) As Long
    Dim byteOffset As Long
    If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then
        If sp < 0 Or sp >= inputBuffer.Length Then
            PeekBufferCharCode = MATCHER_ENDOFINPUT
            Exit Function
        End If
        RefillInputBuffer inputBuffer, inputStr, sp, spDelta
    End If
    byteOffset = (sp - inputBuffer.windowStart) * 2
    PeekBufferCharCode = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
End Function

'-------------------------------------------------------
' Function: NextLineStart
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   search - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Return a zero-based candidate strictly after sp, including EOF after a final
' terminator. Cached searches avoid quadratic rescans on inputs with many lines.
Private Function NextLineStart(ByRef search As LineStartSearchTy, ByRef inputStr As String, ByVal sp As Long) As Long
    Dim from As Long, best As Long
    from = sp + 1 ' InStr is one-based; a terminator here precedes the next start.
    With search
        If Not .initialized Then
            .nextLf = -1: .nextCr = -1: .nextLs = -1: .nextPs = -1
            .initialized = True
        End If
        If .nextLf = -1 Or (.nextLf > 0 And .nextLf < from) Then .nextLf = InStr(from, inputStr, vbLf, vbBinaryCompare)
        If .nextCr = -1 Or (.nextCr > 0 And .nextCr < from) Then .nextCr = InStr(from, inputStr, vbCr, vbBinaryCompare)
        If .nextLs = -1 Or (.nextLs > 0 And .nextLs < from) Then .nextLs = InStr(from, inputStr, ChrW(&H2028), vbBinaryCompare)
        If .nextPs = -1 Or (.nextPs > 0 And .nextPs < from) Then .nextPs = InStr(from, inputStr, ChrW(&H2029), vbBinaryCompare)
        best = .nextLf
        If .nextCr > 0 Then
            If best = 0 Or .nextCr < best Then best = .nextCr
        End If
        If .nextLs > 0 Then
            If best = 0 Or .nextLs < best Then best = .nextLs
        End If
        If .nextPs > 0 Then
            If best = 0 Or .nextPs < best Then best = .nextPs
        End If
    End With
    If best = 0 Then NextLineStart = -1 Else NextLineStart = best
End Function

'-------------------------------------------------------
' Function: LeadingStartAnchor
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Conservatively recognize an unavoidable leading ^, not a ^ in one alternative.
Private Function LeadingStartAnchor(ByRef bytecode() As Long) As Long
    Dim p As Long
    p = bytecode(BYTECODE_IDX_START_AFTER_CAPTURES)
    If (bytecode(p) And REOP_OPCODE_MASK) = REOP_ASSERT_START Then LeadingStartAnchor = bytecode(p)
End Function

'-------------------------------------------------------
' Sub: InitializeLiteralMatcher
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   literal - see vba-regex
'   bytecode - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeLiteralMatcher(ByRef literal As LiteralMatcherTy, ByRef bytecode() As Long)
    Dim literalPc As Long, n As Long, i As Long
    With literal
        .isInitialized = True: .isLiteral = False
        .text = vbNullString: .startAnchorOp = 0: .endAnchorOp = 0
    End With
    If Not GetLiteralLayout(bytecode, literalPc, n, literal.startAnchorOp, literal.endAnchorOp) Then Exit Sub
    literal.text = String$(n, vbNullChar)
    For i = 1 To n
        Mid$(literal.text, i, 1) = ChrW(bytecode(literalPc + i - 1))
    Next
    literal.isLiteral = True
End Sub

'-------------------------------------------------------
' Function: IsLiteralBytecode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' The compiler uses the same layout check without allocating a literal string.
Private Function IsLiteralBytecode(ByRef bytecode() As Long) As Boolean
    Dim literalPc As Long, n As Long, startAnchorOp As Long, endAnchorOp As Long
    IsLiteralBytecode = GetLiteralLayout(bytecode, literalPc, n, startAnchorOp, endAnchorOp)
End Function

'-------------------------------------------------------
' Function: GetLiteralLayout
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'   literalPc - see vba-regex
'   n - see vba-regex
'   startAnchorOp - see vba-regex
'   endAnchorOp - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetLiteralLayout( _
    ByRef bytecode() As Long, ByRef literalPc As Long, ByRef n As Long, _
    ByRef startAnchorOp As Long, ByRef endAnchorOp As Long _
) As Boolean
    Dim p As Long, op As Long
    ' Captures and general assertions remain with the regular matchers. Binary
    ' string operations cannot implement the regex's Unicode case folding.
    If bytecode(BYTECODE_IDX_MAX_PROPER_CAPTURE_SLOT) <> 1 Then Exit Function
    If bytecode(BYTECODE_IDX_N_IDENTIFIERS) <> 0 Then Exit Function
    ' Current compiler output starts with SAVE 0 for the entire match.
    p = bytecode(BYTECODE_IDX_START_ACTUAL) + 2
    If (bytecode(p) And REOP_OPCODE_MASK) = REOP_ASSERT_START Then
        startAnchorOp = bytecode(p): p = p + 1
    End If

    op = bytecode(p)
    If op And MODIFIER_I_ACTIVE Then Exit Function
    Select Case op And REOP_OPCODE_MASK
    Case REOP_CHAR
        literalPc = p + 1: n = 1: p = p + 2
    Case REOP_STRING
        n = bytecode(p + 1): literalPc = p + 2: p = p + 2 + n
    Case REOP_SAVE, REOP_ASSERT_END
        n = 0 ' the empty literal, possibly anchored
    Case Else
        Exit Function
    End Select
    If (bytecode(p) And REOP_OPCODE_MASK) = REOP_ASSERT_END Then
        endAnchorOp = bytecode(p): p = p + 1
    End If
    ' With no subcaptures, SAVE here is the compiler's final SAVE 1; MATCH.
    ' Any other instruction means the pattern has more than a literal body.
    If bytecode(p) <> REOP_SAVE Then Exit Function

    GetLiteralLayout = True
End Function

'-------------------------------------------------------
' Function: LiteralFindMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outMatch - see vba-regex
'   literal - see vba-regex
'   inputStr - see vba-regex
'   matchFrom - see vba-regex
'   multiline - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function LiteralFindMatch( _
    ByRef outMatch As StartLengthPair, ByRef literal As LiteralMatcherTy, _
    ByRef inputStr As String, ByVal matchFrom As Long, ByVal multiline As Boolean _
) As Boolean
    Dim p As Long, n As Long, lastStart As Long, inputLength As Long
    Dim startMultiline As Boolean, endMultiline As Boolean, fixedStart As Boolean
    outMatch.start = 0: outMatch.Length = 0
    inputLength = Len(inputStr): n = Len(literal.text)
    lastStart = inputLength - n + 1
    If matchFrom < 1 Or matchFrom > lastStart Then Exit Function
    startMultiline = (literal.startAnchorOp - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) <> 0
    endMultiline = (literal.endAnchorOp - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) <> 0

    If literal.endAnchorOp <> 0 And Not endMultiline Then
        p = lastStart: fixedStart = True
    ElseIf literal.startAnchorOp <> 0 And Not startMultiline Then
        If matchFrom <> 1 Then Exit Function
        p = 1: fixedStart = True
    Else
        p = matchFrom
    End If
    If fixedStart Then
        If StrComp(Mid$(inputStr, p, n), literal.text, vbBinaryCompare) <> 0 Then Exit Function
    End If
    Do
        If Not fixedStart And n > 0 Then
            p = InStr(p, inputStr, literal.text, vbBinaryCompare)
            If p = 0 Then Exit Function
        End If
        If literal.startAnchorOp <> 0 And p > 1 Then
            If Not startMultiline Then GoTo NextCandidate
            If Not UnicodeIsLineTerminator(PeekInputCharCode(inputStr, p - 2)) Then GoTo NextCandidate
        End If
        If literal.endAnchorOp <> 0 And p + n - 1 < inputLength Then
            If Not endMultiline Then GoTo NextCandidate
            If Not UnicodeIsLineTerminator(PeekInputCharCode(inputStr, p + n - 1)) Then GoTo NextCandidate
        End If
        outMatch.start = p: outMatch.Length = n
        LiteralFindMatch = True
        Exit Function
NextCandidate:
        If fixedStart Then Exit Function
        p = p + 1
        If p > lastStart Then Exit Function
    Loop
End Function

'-------------------------------------------------------
' Function: GetInputCharCode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputStr - see vba-regex
'   sp - see vba-regex
'   spDelta - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function GetInputCharCode(ByRef inputStr As String, ByRef sp As Long, ByVal spDelta As Long) As Long
    If sp >= Len(inputStr) Then
        GetInputCharCode = MATCHER_ENDOFINPUT
    ElseIf sp < 0 Then
        GetInputCharCode = MATCHER_ENDOFINPUT
    Else
        GetInputCharCode = AscW(Mid$(inputStr, sp + 1, 1)) And &HFFFF& ' sp is 0-based and Mid$ is 1-based
        sp = sp + spDelta
    End If
End Function

'-------------------------------------------------------
' Function: PeekInputCharCode
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   inputStr - see vba-regex
'   sp - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function PeekInputCharCode(ByRef inputStr As String, ByRef sp As Long) As Long
    If sp >= Len(inputStr) Then
        PeekInputCharCode = MATCHER_ENDOFINPUT
    ElseIf sp < 0 Then
        PeekInputCharCode = MATCHER_ENDOFINPUT
    Else
        PeekInputCharCode = AscW(Mid$(inputStr, sp + 1, 1)) And &HFFFF& ' sp is 0-based and Mid$ is 1-based
    End If
End Function

'-------------------------------------------------------
' Function: UnicodeReIsWordchar
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   c - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function UnicodeReIsWordchar(c As Long) As Boolean
    If c <= 90 Then ' Z
        If c >= 65 Then UnicodeReIsWordchar = True: Exit Function ' A
        If c > 57 Then UnicodeReIsWordchar = False: Exit Function ' 9
        If c < 48 Then UnicodeReIsWordchar = False: Exit Function ' 0
        UnicodeReIsWordchar = True: Exit Function
    Else
        If c > 122 Then UnicodeReIsWordchar = False: Exit Function ' z
        If c < 97 Then UnicodeReIsWordchar = c = 95: Exit Function ' a, underscore
        UnicodeReIsWordchar = True: Exit Function
    End If
End Function

'-------------------------------------------------------
' Sub: CopyCaptures
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   buf - see vba-regex
'   start - see vba-regex
'   captures - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub CopyCaptures( _
    ByRef buf() As Long, _
    ByVal start As Long, _
    ByRef captures As CapturesTy _
)
    Dim i As Long, pt1 As Long, pt2 As Long

    pt1 = buf(start)
    pt2 = buf(start + 1)
    If pt1 = -1 Then
        With captures.entireMatch: .start = 0: .Length = 0: End With
    ElseIf pt2 < pt1 Then
        With captures.entireMatch: .start = 0: .Length = 0: End With
    Else
        With captures.entireMatch: .start = pt1 + 1: .Length = pt2 - pt1: End With
    End If

    For i = 1 To captures.nNumberedCaptures
        pt1 = buf(start + 2 * i)
        pt2 = buf(start + 2 * i + 1)
        If pt1 = -1 Then
            With captures.numberedCaptures(i - 1): .start = 0: .Length = 0: End With
        ElseIf pt2 < pt1 Then
            With captures.numberedCaptures(i - 1): .start = 0: .Length = 0: End With
        Else
            With captures.numberedCaptures(i - 1): .start = pt1 + 1: .Length = pt2 - pt1: End With
        End If
    Next

    start = start + 2 * captures.nNumberedCaptures + 2
    For i = 0 To captures.nNamedCaptures - 1
        captures.namedCaptures(i) = buf(start + i)
    Next
End Sub

'-------------------------------------------------------
' Function: DfsMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outCaptures - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   stepsLimit - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexDfsMatcher ----
Private Function DfsMatch( _
    ByRef outCaptures As CapturesTy, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    Optional ByVal stepsLimit As Long = DEFAULT_STEPS_LIMIT, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Long
    Dim context As DfsMatcherContext
    DfsMatch = DfsMatchFrom( _
        context, outCaptures, bytecode, inputStr, 0, stepsLimit, _
        multiline:=multiline, dotAll:=dotAll _
    )
End Function

'-------------------------------------------------------
' Function: DfsMatchFrom
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   outCaptures - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   stepsLimit - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'   raiseOnLimit - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function DfsMatchFrom( _
    ByRef context As DfsMatcherContext, _
    ByRef outCaptures As CapturesTy, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal sp As Long, _
    Optional ByVal stepsLimit As Long = DEFAULT_STEPS_LIMIT, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False, _
    Optional ByVal raiseOnLimit As Boolean = False _
) As Long
    Dim nNamedCaptures As Long, nProperCapturePoints As Long, res As Long

    If sp < 0 Or sp > Len(inputStr) Then DfsMatchFrom = -1: Exit Function

    nProperCapturePoints = bytecode(0) + 1
    nNamedCaptures = bytecode(1)
    ' Todo: can we postpone this until we know that we will definitely need to fill outCaptures?
    With outCaptures
        .nNumberedCaptures = nProperCapturePoints \ 2 - 1
        .nNamedCaptures = bytecode(1)
        If .nNumberedCaptures > 0 Then ReDim .numberedCaptures(0 To .nNumberedCaptures - 1) As StartLengthPair
        If .nNamedCaptures > 0 Then ReDim .namedCaptures(0 To .nNamedCaptures - 1) As Long
    End With

    InitializeMatcherContext context, nProperCapturePoints, nProperCapturePoints + nNamedCaptures
    res = DfsRunThreads(outCaptures, context, bytecode, inputStr, sp, stepsLimit, multiline, dotAll, raiseOnLimit)
    If res <> -1 Then
        DfsMatchFrom = res
        Exit Function
    End If

    DfsMatchFrom = -1
End Function

'-------------------------------------------------------
' Sub: InitializeMatcherContext
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   nProperCapturePoints - see vba-regex
'   nCapturePoints - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeMatcherContext(ByRef context As DfsMatcherContext, ByVal nProperCapturePoints As Long, ByVal nCapturePoints As Long)
    With context
        ' Clear stacks
        .matcherStack.Length = 0
        .capturesStack.Length = 0
        .qstack.Length = 0

        .nProperCapturePoints = nProperCapturePoints
        .nCapturePoints = nCapturePoints
        AppendFill .capturesStack, nCapturePoints, -1

        .master = -1
        .capturesRequireCoW = False
        .qTop = 0
    End With
End Sub

'-------------------------------------------------------
' Sub: PushMatcherStackFrame
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   pc - see vba-regex
'   sp - see vba-regex
'   pcLandmark - see vba-regex
'   spDelta - see vba-regex
'   q - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub PushMatcherStackFrame( _
    ByRef context As DfsMatcherContext, _
    ByVal pc As Long, _
    ByVal sp As Long, _
    ByVal pcLandmark As Long, _
    ByVal spDelta As Long, _
    ByVal q As Long _
)
    With context.matcherStack
        If .Length = .Capacity Then
            ' Increase capacity
            If .Capacity < DFS_MATCHER_STACK_MINIMUM_CAPACITY Then .Capacity = DFS_MATCHER_STACK_MINIMUM_CAPACITY Else .Capacity = .Capacity + .Capacity \ 2
            ReDim Preserve .Buffer(0 To .Capacity - 1) As DfsMatcherStackFrame
        End If
        With .Buffer(.Length)
           .master = context.master
           .capturesStackState = context.capturesStack.Length Or (context.capturesRequireCoW And LONG_FIRST_BIT)
           .qStackLength = context.qstack.Length
           .pc = pc
           .sp = sp
           .pcLandmark = pcLandmark
           .spDelta = spDelta
           .q = q
           .qTop = context.qTop
        End With
        .Length = .Length + 1
    End With

    context.capturesRequireCoW = True
End Sub

'-------------------------------------------------------
' Function: PopMatcherStackFrame
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   pc - see vba-regex
'   sp - see vba-regex
'   pcLandmark - see vba-regex
'   spDelta - see vba-regex
'   q - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' If current frame is the last remaining frame, returns false
Private Function PopMatcherStackFrame( _
    ByRef context As DfsMatcherContext, _
    ByRef pc As Long, _
    ByRef sp As Long, _
    ByRef pcLandmark As Long, _
    ByRef spDelta As Long, _
    ByRef q As Long _
) As Boolean
    With context.matcherStack
        If .Length = 0 Then
            PopMatcherStackFrame = False
            Exit Function
        End If

        .Length = .Length - 1
        With .Buffer(.Length)
            context.master = .master
            context.capturesStack.Length = .capturesStackState And LONG_ALL_BUT_FIRST_BIT
            context.qstack.Length = .qStackLength
            context.capturesRequireCoW = (.capturesStackState And LONG_FIRST_BIT) <> 0
            pc = .pc
            sp = .sp
            pcLandmark = .pcLandmark
            spDelta = .spDelta
            q = .q
            context.qTop = .qTop
        End With

        PopMatcherStackFrame = True
    End With
End Function

'-------------------------------------------------------
' Sub: ReturnToMasterDiscardCaptures
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   pc - see vba-regex
'   sp - see vba-regex
'   pcLandmark - see vba-regex
'   spDelta - see vba-regex
'   q - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ReturnToMasterDiscardCaptures( _
    ByRef context As DfsMatcherContext, _
    ByRef pc As Long, _
    ByRef sp As Long, _
    ByRef pcLandmark As Long, _
    ByRef spDelta As Long, _
    ByRef q As Long _
)
    With context.matcherStack
        .Length = context.master
        With .Buffer(.Length)
            context.master = .master
            context.capturesStack.Length = .capturesStackState And LONG_ALL_BUT_FIRST_BIT
            context.qstack.Length = .qStackLength
            context.capturesRequireCoW = (.capturesStackState And LONG_FIRST_BIT) <> 0
            pc = .pc
            sp = .sp
            pcLandmark = .pcLandmark
            spDelta = .spDelta
            q = .q
            context.qTop = .qTop
        End With
    End With
End Sub

'-------------------------------------------------------
' Sub: ReturnToMasterPreserveCaptures
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   pc - see vba-regex
'   sp - see vba-regex
'   pcLandmark - see vba-regex
'   spDelta - see vba-regex
'   q - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ReturnToMasterPreserveCaptures( _
    ByRef context As DfsMatcherContext, _
    ByRef pc As Long, _
    ByRef sp As Long, _
    ByRef pcLandmark As Long, _
    ByRef spDelta As Long, _
    ByRef q As Long _
)
    Dim masterCapturesStackLength As Long, i As Long

    With context.matcherStack
        .Length = context.master
        With .Buffer(.Length)
            context.master = .master
            masterCapturesStackLength = .capturesStackState And LONG_ALL_BUT_FIRST_BIT
            context.qstack.Length = .qStackLength
            context.capturesRequireCoW = (.capturesStackState And LONG_FIRST_BIT) <> 0
            pc = .pc
            sp = .sp
            pcLandmark = .pcLandmark
            spDelta = .spDelta
            q = .q
            context.qTop = .qTop
        End With
    End With

    With context.capturesStack
        If .Length = masterCapturesStackLength Then Exit Sub

        If context.capturesRequireCoW Then
            masterCapturesStackLength = masterCapturesStackLength + context.nCapturePoints
            context.capturesRequireCoW = False
            If .Length = masterCapturesStackLength Then Exit Sub
        End If

        For i = 1 To context.nCapturePoints
            .Buffer(masterCapturesStackLength - i) = .Buffer(.Length - i)
        Next
        .Length = masterCapturesStackLength
    End With
End Sub

'-------------------------------------------------------
' Sub: ReturnToMasterPreserveAll
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   pc - see vba-regex
'   sp - see vba-regex
'   pcLandmark - see vba-regex
'   spDelta - see vba-regex
'   q - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ReturnToMasterPreserveAll( _
    ByRef context As DfsMatcherContext, _
    ByRef pc As Long, _
    ByRef sp As Long, _
    ByRef pcLandmark As Long, _
    ByRef spDelta As Long, _
    ByRef q As Long _
)
    Dim masterCapturesStackLength As Long, i As Long

    ' We need not adjust the q stack, since the frame we return to has the same top q
    ' element as the frame we are returning from. Hence restoring .qTop is sufficient.
    With context.matcherStack
        .Length = context.master
        With .Buffer(.Length)
            context.master = .master
            masterCapturesStackLength = .capturesStackState And LONG_ALL_BUT_FIRST_BIT
            context.capturesRequireCoW = (.capturesStackState And LONG_FIRST_BIT) <> 0
            context.qTop = .qTop
        End With
    End With

    With context.capturesStack
        If .Length = masterCapturesStackLength Then Exit Sub

        If context.capturesRequireCoW Then
            masterCapturesStackLength = masterCapturesStackLength + context.nCapturePoints
            context.capturesRequireCoW = False
            If .Length = masterCapturesStackLength Then Exit Sub
        End If

        For i = 1 To context.nCapturePoints
            .Buffer(masterCapturesStackLength - i) = .Buffer(.Length - i)
        Next
        .Length = masterCapturesStackLength
    End With
End Sub

'-------------------------------------------------------
' Sub: QStackPush
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'   q - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub QStackPush(ByRef context As DfsMatcherContext, ByVal q As Long)
    With context
        AppendThree .qstack, .qTop, .matcherStack.Length, q
        .qTop = .qstack.Length - 1
    End With
End Sub

'-------------------------------------------------------
' Function: QStackPop
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   context - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function QStackPop(ByRef context As DfsMatcherContext) As Long
    With context
        If .qTop = 0 Then
            QStackPop = Q_NONE
            Exit Function
        End If

        QStackPop = .qstack.Buffer(.qTop)
        If .qstack.Buffer(.qTop - 1) = .matcherStack.Length Then .qstack.Length = .qstack.Length - 3
        .qTop = .qstack.Buffer(.qTop - 2)
    End With
End Function

'-------------------------------------------------------
' Function: DfsRunThreads
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outCaptures - see vba-regex
'   context - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   stepsLimit - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'   raiseOnLimit - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function DfsRunThreads( _
    ByRef outCaptures As CapturesTy, _
    ByRef context As DfsMatcherContext, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal sp As Long, _
    ByVal stepsLimit As Long, _
    ByVal multiline As Boolean, _
    ByVal dotAll As Boolean, _
    Optional ByVal raiseOnLimit As Boolean = False _
) As Long
    Dim pc As Long

    ' To avoid infinite loops
    Dim pcLandmark As Long

    Dim op As Long
    Dim c1 As Long, c2 As Long
    Dim t As Long
    Dim n As Long
    Dim successfulMatch As Boolean
    Dim r1 As Long, r2 As Long
    Dim b1 As Boolean, b2 As Boolean
    Dim aa As Long, bb As Long, mm As Long
    Dim idx As Long, off As Long
    Dim q As Long, qmin As Long, qmax As Long, qq As Long
    Dim qexact As Long
    Dim stepsCount As Long
    Dim spDelta As Long ' 1 when we walk forwards and -1 when we walk backwards
    Dim searchDotPc As Long, searchChar As String, literalPc As Long
    Dim searchAnchor As Boolean, searchMultiline As Boolean, searchRanges As Long
    Dim lineSearch As LineStartSearchTy
    Dim inputLength As Long, byteOffset As Long, chunk As Long
    Dim inputBuffer As InputBufferTy
    Dim referenceBuffer As InputBufferTy, referenceBufferInitialized As Boolean

    pc = bytecode(BYTECODE_IDX_START_WITH_PREFIX)
    pcLandmark = -1
    stepsCount = 0
    spDelta = 1
    q = Q_NONE
    InitializeInputBuffer inputBuffer, inputStr
    inputLength = inputBuffer.Length
    searchDotPc = -1
    ' Optimize the compiler's search prefix, retaining normal backtracking within
    ' each candidate. Leave explicit VM step budgets unchanged.
    If stepsLimit = DEFAULT_STEPS_LIMIT Then
        literalPc = bytecode(BYTECODE_IDX_START_AFTER_CAPTURES)
        op = bytecode(literalPc)
        If (op And REOP_OPCODE_MASK) = REOP_ASSERT_START Then
            searchAnchor = True
            searchMultiline = (op - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) <> 0
            searchDotPc = pc + 2
        ElseIf (op And REOP_OPCODE_MASK) = REOP_RANGES Or _
            (op And REOP_OPCODE_MASK) = REOP_INVRANGES Then
            searchRanges = literalPc
            searchDotPc = pc + 2
        ElseIf (op And MODIFIER_I_ACTIVE) = 0 Then
            Select Case op And REOP_OPCODE_MASK
            Case REOP_CHAR
                searchChar = ChrW(bytecode(literalPc + 1))
            Case REOP_STRING
                searchChar = ChrW(bytecode(literalPc + 2))
            End Select
            If Len(searchChar) > 0 Then searchDotPc = pc + 2
        End If
    End If

    GoTo ContinueLoopSuccess

    ' BEGIN LOOP
ContinueLoopFail:
        If Not PopMatcherStackFrame(context, pc, sp, pcLandmark, spDelta, q) Then
            DfsRunThreads = -1
            Exit Function
        End If

ContinueLoopSuccess:
        ' TODO: Was a to prevent an infinite loop! Still necessary?
        stepsCount = stepsCount + 1
        If stepsCount >= stepsLimit Then
            If raiseOnLimit Then Err.Raise REGEX_ERR_STEP_LIMIT
            DfsRunThreads = -1
            Exit Function
        End If

        op = bytecode(pc): pc = pc + 1

        ' The following statement depends on the numerical values of our constants!
        ' The following comment line serves as a marker enabling us to locate this line of
        ' code by doing a find:
        ' __REOP_NUMERICAL_VALUES__

        On op And REOP_OPCODE_MASK GoTo _
            Match, L_CHAR, L_DOT, L_RANGES, L_INVRANGES, _
            L_JUMP, L_SPLIT1, L_SPLIT2, L_SAVE, L_SET_NAMED, _
            L_LOOKPOS, L_LOOKNEG, L_BACKREFERENCE, L_ASSERT_START, L_ASSERT_END, _
            L_ASSERT_WORD_BOUNDARY, L_ASSERT_NOT_WORD_BOUNDARY, _
                L_REPEAT_EXACTLY_INIT, L_REPEAT_EXACTLY_START, L_REPEAT_EXACTLY_END, _
            L_REPEAT_MAX_HUMBLE_INIT, L_REPEAT_MAX_HUMBLE_START, _
                L_REPEAT_MAX_HUMBLE_END, L_REPEAT_MAX_GREEDY_INIT, _
                L_REPEAT_MAX_GREEDY_START, _
            L_REPEAT_MAX_GREEDY_END, L_CHECK_LOOKAHEAD, L_CHECK_LOOKBEHIND, _
                L_END_LOOKPOS, L_END_LOOKNEG, _
            L_COMMIT_POSSESSIVE, ContinueLoopFail, L_STRING, InternalError, InternalError, _
            InternalError, L_LOOP, L_LOOP, ContinueLoopSuccess

        GoTo InternalError

L_END_LOOKPOS:
        ' Reached if pattern inside a positive lookahead matched.
        ReturnToMasterPreserveCaptures context, pc, sp, pcLandmark, spDelta, q
        ' Now we are at the REOP_LOOKPOS opcode.
        pc = pc + 1
        n = bytecode(pc): pc = pc + 1
        pc = pc + n
        GoTo ContinueLoopSuccess

L_END_LOOKNEG:
        ' Reached if pattern inside a positive lookahead matched.
        ReturnToMasterDiscardCaptures context, pc, sp, pcLandmark, spDelta, q
        GoTo ContinueLoopFail

L_CHAR:
        pcLandmark = pc - 1
        c1 = bytecode(pc): pc = pc + 1
        ' Intentionally inline the buffered UTF-16 read: VBA helper calls are
        ' expensive. Keep this sequence in sync with L_DOT and L_RANGES.
        If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then
            If sp < 0 Or sp >= inputLength Then
                c2 = MATCHER_ENDOFINPUT
                GoTo CharCodeReady
            End If
            RefillInputBuffer inputBuffer, inputStr, sp, spDelta
        End If
        byteOffset = (sp - inputBuffer.windowStart) * 2
        c2 = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
        sp = sp + spDelta
CharCodeReady:
        If op And MODIFIER_I_ACTIVE Then
            c2 = ReCanonicalizeChar(c2)
        End If
        If c1 <> c2 Then GoTo ContinueLoopFail
        GoTo ContinueLoopSuccess

L_STRING:
        pcLandmark = pc - 1
        n = bytecode(pc): pc = pc + 1
        ' Check the complete span once, then avoid two helper calls per code unit.
        ' Backward execution points at the next character, not at its boundary.
        If spDelta > 0 Then
            If sp < 0 Or n > inputLength - sp Then GoTo ContinueLoopFail
        Else
            If sp >= inputLength Or n > sp + 1 Then GoTo ContinueLoopFail
        End If
        Do While n > 0
            If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then RefillInputBuffer inputBuffer, inputStr, sp, spDelta
            If spDelta > 0 Then chunk = inputBuffer.windowEnd - sp Else chunk = sp - inputBuffer.windowStart + 1
            If chunk > n Then chunk = n
            byteOffset = (sp - inputBuffer.windowStart) * 2
            If op And MODIFIER_I_ACTIVE Then
                For idx = pc To pc + chunk - 1
                    c2 = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
                    c2 = ReCanonicalizeChar(c2)
                    If bytecode(idx) <> c2 Then GoTo ContinueLoopFail
                    sp = sp + spDelta: byteOffset = byteOffset + 2 * spDelta
                Next
            Else
                For idx = pc To pc + chunk - 1
                    c2 = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
                    If bytecode(idx) <> c2 Then GoTo ContinueLoopFail
                    sp = sp + spDelta: byteOffset = byteOffset + 2 * spDelta
                Next
            End If
            pc = pc + chunk: n = n - chunk
        Loop
        GoTo ContinueLoopSuccess

L_DOT:
        pcLandmark = pc - 1
        If pcLandmark = searchDotPc And spDelta > 0 Then
            ' The preferred branch has already failed at sp. Resume at the next
            ' candidate, preserving the prefix's leftmost-first search order.
            If searchAnchor Then
                If Not searchMultiline Then GoTo ContinueLoopFail
                idx = NextLineStart(lineSearch, inputStr, sp)
                If idx < 0 Then GoTo ContinueLoopFail
                sp = idx
            ElseIf searchRanges > 0 Then
                idx = NextSearchCandidate(bytecode, inputStr, sp + 1, searchChar, searchRanges)
                If idx < 0 Then GoTo ContinueLoopFail
                sp = idx
            Else
                idx = InStr(sp + 2, inputStr, searchChar, vbBinaryCompare)
                If idx = 0 Then GoTo ContinueLoopFail
                sp = idx - 1
            End If
            pc = bytecode(BYTECODE_IDX_START_WITH_PREFIX)
            GoTo ContinueLoopSuccess
        End If
        ' Intentionally inline the buffered UTF-16 read: VBA helper calls are
        ' expensive. Keep this sequence in sync with L_CHAR and L_RANGES.
        If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then
            If sp < 0 Or sp >= inputLength Then GoTo ContinueLoopFail
            RefillInputBuffer inputBuffer, inputStr, sp, spDelta
        End If
        byteOffset = (sp - inputBuffer.windowStart) * 2
        c1 = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
        sp = sp + spDelta
        If op - (dotAll And MODIFIER_S_WRITE) And MODIFIER_S_ACTIVE Then GoTo ContinueLoopSuccess
        If UnicodeIsLineTerminator(c1) Then GoTo ContinueLoopFail
        GoTo ContinueLoopSuccess

L_RANGES:
L_INVRANGES:
        pcLandmark = pc - 1
        n = bytecode(pc): pc = pc + 1 ' assert: >= 1
        ' Intentionally inline the buffered UTF-16 read: VBA helper calls are
        ' expensive. Keep this sequence in sync with L_CHAR and L_DOT.
        If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then
            If sp < 0 Or sp >= inputLength Then GoTo ContinueLoopFail
            RefillInputBuffer inputBuffer, inputStr, sp, spDelta
        End If
        byteOffset = (sp - inputBuffer.windowStart) * 2
        c1 = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
        sp = sp + spDelta
        If op And MODIFIER_I_ACTIVE Then
            c1 = ReCanonicalizeChar(c1)
        End If

        aa = pc - 1
        pc = pc + 2 * n
        bb = pc + 1

        ' We are doing a binary search here.
        Do
            mm = aa + 2 * ((bb - aa) \ 4)
            If bytecode(mm) >= c1 Then bb = mm Else aa = mm

            If bb - aa = 2 Then
                ' bb is the first upper bound index s.t. ary(bb)>=v
                If bb >= pc Then successfulMatch = False Else successfulMatch = bytecode(bb - 1) <= c1
                Exit Do
            End If
        Loop

        If ((op And REOP_OPCODE_MASK) = REOP_RANGES) <> successfulMatch Then GoTo ContinueLoopFail

        GoTo ContinueLoopSuccess

L_ASSERT_START:
        If sp + (1 - spDelta) \ 2 <= 0 Then GoTo ContinueLoopSuccess
        If 0 = (op - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) Then GoTo ContinueLoopFail
        c1 = PeekBufferCharCode(inputBuffer, inputStr, sp - (spDelta + 1) \ 2)
        ' E5 Sections 15.10.2.8, 7.3
        If UnicodeIsLineTerminator(c1) Then GoTo ContinueLoopSuccess
        GoTo ContinueLoopFail

L_ASSERT_END:
        c1 = PeekBufferCharCode(inputBuffer, inputStr, sp - (spDelta - 1) \ 2)
        If c1 = MATCHER_ENDOFINPUT Then GoTo ContinueLoopSuccess
        If 0 = (op - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) Then GoTo ContinueLoopFail
        If UnicodeIsLineTerminator(c1) Then GoTo ContinueLoopSuccess
        GoTo ContinueLoopFail

L_ASSERT_WORD_BOUNDARY:
L_ASSERT_NOT_WORD_BOUNDARY:
        '
        '  E5 Section 15.10.2.6.  The previous and current character
        '  should -not- be canonicalized as they are now.  However,
        '  canonicalization does not affect the result of IsWordChar()
        '  (which depends on Unicode characters never canonicalizing
        '  into ASCII characters) so this does not matter.
        aa = sp + (1 - spDelta) \ 2
        If aa <= 0 Then
            b1 = False  ' not a wordchar
        Else
            b1 = UnicodeReIsWordchar(PeekBufferCharCode(inputBuffer, inputStr, aa - 1))
        End If
        If aa >= Len(inputStr) Then
            b2 = False ' not a wordchar
        Else
            b2 = UnicodeReIsWordchar(PeekBufferCharCode(inputBuffer, inputStr, aa))
        End If

        If ((op And REOP_OPCODE_MASK) = REOP_ASSERT_WORD_BOUNDARY) = (b1 = b2) Then GoTo ContinueLoopFail

        GoTo ContinueLoopSuccess

L_JUMP:
        n = bytecode(pc): pc = pc + 1
        If n > 0 Then
            ' forward jump (disjunction)
            pc = pc + n
            GoTo ContinueLoopSuccess
        Else
            ' backward jump (end of loop)
            t = pc + n
            If pcLandmark <= t Then GoTo ContinueLoopSuccess ' empty match

            pc = t: pcLandmark = t
            GoTo ContinueLoopSuccess
        End If

L_LOOP:
        n = bytecode(pc): pc = pc + 1
        t = pc + n
        ' The body target is explicit. Its preceding entry marker gives nested
        ' repetitions distinct landmarks even when their first atom is shared.
        If pcLandmark < t Then GoTo ContinueLoopSuccess
        pcLandmark = t - 1
        If op = REOP_LOOP_GREEDY Then
            PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q
            pc = t
        Else
            PushMatcherStackFrame context, t, sp, pcLandmark, spDelta, q
        End If
        GoTo ContinueLoopSuccess

L_SPLIT1:
        ' split1: prefer direct execution (no jump)
        n = bytecode(pc): pc = pc + 1
        PushMatcherStackFrame context, pc + n, sp, pcLandmark, spDelta, q
        If op And REOP_FLAG_POSSESSIVE Then context.master = context.matcherStack.Length - 1
        GoTo ContinueLoopSuccess

L_SPLIT2:
        ' split2: prefer jump execution (not direct)
        n = bytecode(pc): pc = pc + 1
        PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q
        pc = pc + n
        GoTo ContinueLoopSuccess

L_REPEAT_EXACTLY_INIT:
L_REPEAT_MAX_HUMBLE_INIT:
L_REPEAT_MAX_GREEDY_INIT:
        QStackPush context, q
        q = -1
        GoTo ContinueLoopSuccess

L_REPEAT_EXACTLY_START:
        pc = pc + 2 ' skip arguments
        q = q + 1
        If op And REOP_FLAG_POSSESSIVE Then
            PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q
            context.master = context.matcherStack.Length - 1
            pc = pc + 1 ' jump over REOP_FAIL
        End If
        GoTo ContinueLoopSuccess

L_REPEAT_EXACTLY_END:
        qexact = bytecode(pc): pc = pc + 1 ' quantity
        n = bytecode(pc): pc = pc + 1 ' offset
        If q + 1 < qexact Then
            t = pc - n - 3
            If pcLandmark > t Then pcLandmark = t
            pc = t
        Else
            q = QStackPop(context)
        End If
        GoTo ContinueLoopSuccess

L_REPEAT_MAX_HUMBLE_START:
        qmax = bytecode(pc): pc = pc + 1
        n = bytecode(pc): pc = pc + 1

        q = q + 1
        If q < qmax Then PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q

        q = QStackPop(context)
        pc = pc + n
        GoTo ContinueLoopSuccess

L_REPEAT_MAX_HUMBLE_END:
        pc = pc + 1  ' skip first argument: quantity
        n = bytecode(pc): pc = pc + 1 ' offset
        t = pc - n - 3
        If pcLandmark <= t Then GoTo ContinueLoopFail ' empty match

        pc = t: pcLandmark = t
        GoTo ContinueLoopSuccess

L_REPEAT_MAX_GREEDY_START:
        qmax = bytecode(pc): pc = pc + 1
        n = bytecode(pc): pc = pc + 1

        q = q + 1
        If q < qmax Then
            qq = QStackPop(context)
            PushMatcherStackFrame context, pc + n, sp, pcLandmark, spDelta, qq
            QStackPush context, qq
            If op And REOP_FLAG_POSSESSIVE Then context.master = context.matcherStack.Length - 1
        Else
            pc = pc + n
            q = QStackPop(context)
        End If

        GoTo ContinueLoopSuccess

L_REPEAT_MAX_GREEDY_END:
        pc = pc + 1 ' Skip first argument: quantity
        n = bytecode(pc): pc = pc + 1 ' offset
        t = pc - n - 3
        If pcLandmark <= t Then GoTo ContinueLoopSuccess ' empty match

        pc = t: pcLandmark = t
        GoTo ContinueLoopSuccess

L_SAVE:
        r1 = bytecode(pc): pc = pc + 1
        If r1 >= context.nCapturePoints Then GoTo InternalError
            ' r1 is unsigned, < 0 check is not necessary
        r2 = sp + (1 - spDelta) \ 2
        idx = 0
        GoTo L_SAVE_Common

L_SET_NAMED:
        r1 = bytecode(pc): pc = pc + 1
        If r1 >= context.nCapturePoints Then GoTo InternalError
        r2 = bytecode(pc): pc = pc + 1
        idx = -1
        ' fallthrough

L_SAVE_Common:
        With context
            If .capturesRequireCoW Then
                AppendSlice .capturesStack, .capturesStack.Length - .nCapturePoints, .nCapturePoints
                .capturesRequireCoW = False
            End If
            .capturesStack.Buffer( _
                .capturesStack.Length + (.nProperCapturePoints And idx) - .nCapturePoints + r1 _
            ) = r2
        End With
        GoTo ContinueLoopSuccess

L_CHECK_LOOKAHEAD:
        PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q
        context.master = context.matcherStack.Length - 1
        pc = pc + 2 ' jump over following REOP_LOOKPOS or REOP_LOOKNEG
        ' When we're moving forward, we are at the correct position. When we're moving backward, we have to step one towards the end.
        sp = sp + (1 - spDelta) \ 2
        spDelta = 1
        ' We could set pcLandmark to -1 again here, but we can be sure that pcLandmark < beginning of lookahead, so we can skip that
        GoTo ContinueLoopSuccess

L_CHECK_LOOKBEHIND:
        PushMatcherStackFrame context, pc, sp, pcLandmark, spDelta, q
        context.master = context.matcherStack.Length - 1
        pc = pc + 2 ' jump over following REOP_LOOKPOS or REOP_LOOKNEG
        ' When we're moving backward, we are at the correct position. When we're moving forward, we have to step one towards the beginning.
        sp = sp - (spDelta + 1) \ 2
        spDelta = -1
        ' We could set pcLandmark to -1 again here, but we can be sure that pcLandmark < beginning of lookahead, so we can skip that
        GoTo ContinueLoopSuccess

L_LOOKPOS:
        ' This point will only be reached if the pattern inside a negative lookahead/back did not match.
        n = bytecode(pc): pc = pc + 1
        pc = pc + n
        GoTo ContinueLoopFail

L_LOOKNEG:
        ' This point will only be reached if the pattern inside a negative lookahead/back did not match.
        n = bytecode(pc): pc = pc + 1
        pc = pc + n
        GoTo ContinueLoopSuccess

L_BACKREFERENCE:
        '
        ' Case-sensitive captures are dynamic literals: compare their complete
        ' UTF-16 spans. Case-insensitive captures require regex canonicalization.
        '
        '  Note: back-reference index which is 0 or higher than
        '  NCapturingParens (= number of capturing parens in the
        '  -entire- regexp) is a compile time error.  However, a
        '  backreference referring to a valid capture which has
        '  not matched anything always succeeds!  See E5 Section
        '  15.10.2.9, step 5, sub-step 3.

        pcLandmark = pc - 1
        idx = 2 * bytecode(pc): pc = pc + 1 ' backref n -> saved indices [n*2, n*2+1]
        If idx < 2 Then GoTo InternalError
        If idx + 1 >= context.nCapturePoints Then GoTo InternalError
        off = context.capturesStack.Length - context.nCapturePoints + idx
        aa = context.capturesStack.Buffer(off)
        bb = context.capturesStack.Buffer(off + 1)
        If (aa >= 0) And (bb >= 0) Then
            n = bb - aa
            If n > 0 Then
                If spDelta > 0 Then
                    If sp < 0 Or n > inputLength - sp Then GoTo ContinueLoopFail
                    off = sp + 1
                Else
                    If sp >= inputLength Or n > sp + 1 Then GoTo ContinueLoopFail
                    off = sp - n + 2
                End If
                If (op And MODIFIER_I_ACTIVE) = 0 Then
                    If StrComp(Mid$(inputStr, aa + 1, n), Mid$(inputStr, off, n), vbBinaryCompare) <> 0 Then GoTo ContinueLoopFail
                    sp = sp + spDelta * n
                    GoTo ContinueLoopSuccess
                End If
                ' Folded comparisons alternate between distant spans. Keep a
                ' second window, then compare contiguous chunks without calling
                ' the character reader twice for every UTF-16 code unit.
                If Not referenceBufferInitialized Then
                    InitializeInputBuffer referenceBuffer, inputStr
                    referenceBufferInitialized = True
                End If
                If spDelta > 0 Then off = aa Else off = bb - 1
                Do While n > 0
                    If off < referenceBuffer.windowStart Or off >= referenceBuffer.windowEnd Then RefillInputBuffer referenceBuffer, inputStr, off, spDelta
                    If sp < inputBuffer.windowStart Or sp >= inputBuffer.windowEnd Then RefillInputBuffer inputBuffer, inputStr, sp, spDelta
                    If spDelta > 0 Then
                        chunk = referenceBuffer.windowEnd - off
                        t = inputBuffer.windowEnd - sp
                    Else
                        chunk = off - referenceBuffer.windowStart + 1
                        t = sp - inputBuffer.windowStart + 1
                    End If
                    If chunk > t Then chunk = t
                    If chunk > n Then chunk = n
                    aa = (off - referenceBuffer.windowStart) * 2
                    bb = (sp - inputBuffer.windowStart) * 2
                    For idx = 1 To chunk
                        c1 = CLng(referenceBuffer.bytes(aa)) Or (CLng(referenceBuffer.bytes(aa + 1)) * 256&)
                        c2 = CLng(inputBuffer.bytes(bb)) Or (CLng(inputBuffer.bytes(bb + 1)) * 256&)
                        If c1 <> c2 Then
                            If ReCanonicalizeChar(c1) <> ReCanonicalizeChar(c2) Then GoTo ContinueLoopFail
                        End If
                        sp = sp + spDelta: off = off + spDelta
                        aa = aa + 2 * spDelta: bb = bb + 2 * spDelta
                    Next
                    n = n - chunk
                Loop
            End If
        Else
            ' An unmatched capture is an empty backreference.
        End If
        GoTo ContinueLoopSuccess

L_COMMIT_POSSESSIVE:
        ReturnToMasterPreserveAll context, pc, sp, pcLandmark, spDelta, q
        GoTo ContinueLoopSuccess

    ' END LOOP

Match:
    CopyCaptures context.capturesStack.Buffer, _
        context.capturesStack.Length - context.nCapturePoints, outCaptures
    DfsRunThreads = sp
    Exit Function

InternalError:
    ' TODO: Raise correct exception
    Err.Raise 3000
End Function

'-------------------------------------------------------
' Function: NextSearchCandidate
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'   text - see vba-regex
'   sp - see vba-regex
'   prefix - see vba-regex
'   ranges - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function NextSearchCandidate(ByRef bytecode() As Long, ByRef text As String, ByVal sp As Long, _
    ByRef prefix As String, ByVal ranges As Long) As Long
    Dim c As Long, n As Long, lo As Long, hi As Long, rangeMid As Long, found As Boolean, op As Long
    If Len(prefix) > 0 Then
        NextSearchCandidate = InStr(sp + 1, text, prefix, vbBinaryCompare) - 1
        Exit Function
    End If
    If ranges > 0 Then
        op = bytecode(ranges): n = bytecode(ranges + 1)
        Do While sp < Len(text)
            c = AscW(Mid$(text, sp + 1, 1)) And &HFFFF&
            If op And MODIFIER_I_ACTIVE Then c = ReCanonicalizeChar(c)
            lo = 0: hi = n - 1: found = False
            Do While lo <= hi
                rangeMid = (lo + hi) \ 2
                If c < bytecode(ranges + 2 + 2 * rangeMid) Then
                    hi = rangeMid - 1
                ElseIf c > bytecode(ranges + 3 + 2 * rangeMid) Then
                    lo = rangeMid + 1
                Else
                    found = True: Exit Do
                End If
            Loop
            If found = ((op And REOP_OPCODE_MASK) = REOP_RANGES) Then NextSearchCandidate = sp: Exit Function
            sp = sp + 1
        Loop
        NextSearchCandidate = -1
    Else
        NextSearchCandidate = sp
    End If
End Function

'-------------------------------------------------------
' Function: ThreadSetTreeFindPosition
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outParent - see vba-regex
'   outAsRightHandChild - see vba-regex
'   buf - see vba-regex
'   root - see vba-regex
'   pc - see vba-regex
'   strOffset - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexNfaThreadPool ----
' returns
' * index of node if node was found; in that case out parameters will remain unchanged
' * -1 otherwise, then the out parameters will indicate where the new node would have to be inserted
Private Function ThreadSetTreeFindPosition( _
    ByRef outParent As Long, ByRef outAsRightHandChild As Boolean, _
    ByRef buf() As ThreadSetNode, ByVal root As Long, ByVal pc As Long, _
    strOffset As Long _
) As Long
    Dim cmp As Long, cur As Long, p As Long, rhc As Boolean

    cur = root: p = -1: rhc = False
    Do Until cur = -1
        ' Comparator
        cmp = pc - buf(cur).pc
        If cmp < 0 Then
            p = cur: rhc = False
            cur = buf(cur).rbChild(0)
        ElseIf cmp = 0 Then
            cmp = strOffset - buf(cur).strOffset
            If cmp < 0 Then
                p = cur: rhc = False
                cur = buf(cur).rbChild(0)
            ElseIf cmp = 0 Then
                ThreadSetTreeFindPosition = cur
                Exit Function
            Else
                p = cur: rhc = True
                cur = buf(cur).rbChild(1)
            End If
        Else
            p = cur: rhc = True
            cur = buf(cur).rbChild(1)
        End If
    Loop
    outParent = p: outAsRightHandChild = rhc: ThreadSetTreeFindPosition = -1
End Function

'-------------------------------------------------------
' Sub: ThreadSetTreeInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   buf - see vba-regex
'   outRoot - see vba-regex
'   newNode - see vba-regex
'   parent - see vba-regex
'   asRightHandChild - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Algorithm adapted from https://en.wikipedia.org/w/index.php?title=Red%E2%80%93black_tree&oldid=1150140777
Private Sub ThreadSetTreeInsert( _
    ByRef buf() As ThreadSetNode, ByRef outRoot As Long, _
    ByVal newNode As Long, ByVal parent As Long, ByVal asRightHandChild As Boolean _
)
    Dim g As Long, u As Long, p As Long, n As Long, pIsRhc As Boolean
    Dim gg As Long, b As Long, c As Long, x As Long, y As Long, z As Long, nIsRhc As Boolean

    With buf(newNode)
        .rbIsBlack = False
        .rbChild(0) = -1
        .rbChild(1) = -1
        .rbParent = parent
    End With
    If parent = -1 Then
        outRoot = newNode
        Exit Sub
    End If

    buf(parent).rbChild(-asRightHandChild) = newNode

    n = newNode: p = parent
    Do
        If buf(p).rbIsBlack Then Exit Sub
        ' p red
        g = buf(p).rbParent
        If g = -1 Then ' p red and root
            buf(p).rbIsBlack = True
            Exit Sub
        End If
        ' p red and not root (g exists)
        ' u is supposed to refer to the brother of p
        pIsRhc = buf(g).rbChild(1) = p
        u = buf(g).rbChild(1 + pIsRhc)
        If u = -1 Then GoTo ExitWithRotation
        If buf(u).rbIsBlack Then GoTo ExitWithRotation

        ' p and u red, g exists
        buf(p).rbIsBlack = True
        buf(u).rbIsBlack = True
        buf(g).rbIsBlack = False
        n = g
        p = buf(n).rbParent
    Loop Until p = -1
    Exit Sub

ExitWithRotation: ' p red and u black (or does not exist), g exists
    ' For an explanation of the following, see
    '   https://en.wikibooks.org/w/index.php?title=F_Sharp_Programming/Advanced_Data_Structures&oldid=4052491 ,
    '   Section 3.1 ("Red Black Trees"), second diagram (following the sentence "The center tree is the balanced version.").
    nIsRhc = buf(p).rbChild(1) = n
    If pIsRhc = nIsRhc Then ' outer child
        y = p
        If pIsRhc Then
            b = buf(p).rbChild(0): c = buf(n).rbChild(0): x = g: z = n
        Else
            b = buf(n).rbChild(1): c = buf(p).rbChild(1): x = n: z = g
        End If
    Else ' inner child
        y = n: With buf(n): b = .rbChild(0): c = .rbChild(1): End With
        If pIsRhc Then
            x = g: z = p
        Else
            x = p: z = g
        End If
    End If

    gg = buf(g).rbParent

    With buf(x): .rbIsBlack = False: .rbParent = y: .rbChild(1) = b: End With
    With buf(y): .rbIsBlack = True: .rbParent = gg: .rbChild(0) = x: .rbChild(1) = z: End With
    With buf(z): .rbIsBlack = False: .rbParent = y: .rbChild(0) = c: End With

    If b <> -1 Then buf(b).rbParent = x
    If c <> -1 Then buf(c).rbParent = z

    If gg = -1 Then
        outRoot = y
    Else
        With buf(gg): .rbChild(-(.rbChild(1) = g)) = y: End With
    End If
End Sub

'-------------------------------------------------------
' Function: ThreadSetInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   Buffer - see vba-regex
'   root - see vba-regex
'   pc - see vba-regex
'   strOffset - see vba-regex
'   outNode - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' returns True if element was actually inserted, False if element existed already
Private Function ThreadSetInsert( _
    ByRef Buffer As ThreadSetBuffer, ByRef root As Long, _
    ByVal pc As Long, strOffset As Long, Optional ByRef outNode As Long _
) As Boolean
    Dim pos As Long, parent As Long, asRhc As Boolean
    With Buffer
        pos = ThreadSetTreeFindPosition( _
            parent, asRhc, Buffer.buf, root, pc, strOffset _
        )
        If pos <> -1 Then outNode = pos: ThreadSetInsert = False: Exit Function
        outNode = .nUsed

        If .Capacity = .nUsed Then
            .Capacity = .Capacity + .Capacity \ 2
            ReDim Preserve .buf(0 To .Capacity - 1) As ThreadSetNode
        End If
        With .buf(.nUsed)
            .conditions = 0
            .pc = pc
            .strOffset = strOffset
        End With
        ThreadSetTreeInsert .buf, root, .nUsed, parent, asRhc
        .nUsed = .nUsed + 1
        ThreadSetInsert = True
    End With
End Function

'-------------------------------------------------------
' Function: ThreadSetVisitConditions
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   Buffer - see vba-regex
'   root - see vba-regex
'   pc - see vba-regex
'   strOffset - see vba-regex
'   conditions - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Explore a state at most once per possible next-character category. Earlier
' paths dominate only the categories they cover; the caller keeps the remainder.
Private Function ThreadSetVisitConditions( _
    ByRef Buffer As ThreadSetBuffer, ByRef root As Long, _
    ByVal pc As Long, ByVal strOffset As Long, ByRef conditions As Long _
) As Boolean
    Dim node As Long
    ThreadSetInsert Buffer, root, pc, strOffset, node
    With Buffer.buf(node)
        conditions = conditions And Not .conditions
        .conditions = .conditions Or conditions
    End With
    ThreadSetVisitConditions = conditions <> 0
End Function

'-------------------------------------------------------
' Sub: NfaAllocateBuffers
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   pool - see vba-regex
'   nCapturePoints - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexNfaMatcher ----
Private Sub NfaAllocateBuffers(ByRef pool As NfaBuffers, ByVal nCapturePoints As Long)
    Dim cflCapacityInEntries As Long, lastStart As Long
    With pool
        With .thrdLists
            .Capacity = 2 * DEFAULT_MINIMUM_THREADLIST_CAPACITY
            ReDim .buf(0 To .Capacity - 1) As ThreadListEntry
        End With

        With .thrdSetBuffer
            .Capacity = 2 * DEFAULT_MINIMUM_THREADLIST_CAPACITY
            ReDim .buf(0 To .Capacity - 1) As ThreadSetNode
        End With

        With .cflBuffer
            If nCapturePoints = 0 Then
                .capacityInFrames = 1
            Else
                .capacityInFrames = DEFAULT_MINIMUM_THREADLIST_CAPACITY
            End If
            .frameSize = nCapturePoints + 1
            cflCapacityInEntries = .capacityInFrames * .frameSize
            ReDim .buf(0 To cflCapacityInEntries - 1) As Long
            lastStart = cflCapacityInEntries - .frameSize
            .buf(lastStart) = -1& - .frameSize - lastStart
            .topUnused = 0
        End With
    End With
End Sub

'-------------------------------------------------------
' Sub: SwitchToDuplicateCaptureFrame
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   cflBuffer - see vba-regex
'   captureFrameStart - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub SwitchToDuplicateCaptureFrame(ByRef cflBuffer As CaptureFrameListBuffer, ByRef captureFrameStart As Long)
    Dim oldCapacityInFrames As Long, newCapacityInEntries As Long, lastStart As Long
    Dim newCaptureFrameStart As Long, i As Long, j As Long, e As Long
    ' assert: pool.cflBuffer.buf(captureFrameStart) > 1
    With cflBuffer
        If .topUnused = -1 Then
            ' increase capacity
            oldCapacityInFrames = .capacityInFrames
            .capacityInFrames = oldCapacityInFrames + oldCapacityInFrames \ 2
            newCapacityInEntries = .capacityInFrames * .frameSize
            ReDim Preserve .buf(0 To newCapacityInEntries - 1) As Long
            lastStart = newCapacityInEntries - .frameSize
            .buf(lastStart) = -1& - .frameSize - lastStart
            .topUnused = oldCapacityInFrames * .frameSize
        End If
        newCaptureFrameStart = .topUnused
        .topUnused = .buf(newCaptureFrameStart) + .frameSize + newCaptureFrameStart
        .buf(newCaptureFrameStart) = 1 ' reference count
        .buf(captureFrameStart) = .buf(captureFrameStart) - 1
        i = newCaptureFrameStart + 1
        e = newCaptureFrameStart + .frameSize - 1
        j = captureFrameStart + 1
        Do While i <= e: .buf(i) = .buf(j): i = i + 1: j = j + 1: Loop
    End With
    captureFrameStart = newCaptureFrameStart
End Sub

'-------------------------------------------------------
' Function: NfaMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outCaptures - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function NfaMatch( _
    ByRef outCaptures As CapturesTy, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Long
    NfaMatch = NfaMatchFrom( _
        outCaptures, bytecode, inputStr, 0, _
        multiline:=multiline, dotAll:=dotAll _
    )
End Function

'-------------------------------------------------------
' Function: NfaMatchFrom
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outCaptures - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'   matchAt - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function NfaMatchFrom( _
    ByRef outCaptures As CapturesTy, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal sp As Long, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False, _
    Optional ByVal matchAt As Boolean = False _
) As Long
    Dim pool As NfaBuffers
    Dim inputBuffer As InputBufferTy
    Dim i As Long
    Dim nNamedCaptures As Long, nProperCapturePoints As Long, res As Long

    If sp < 0 Or sp > Len(inputStr) Then NfaMatchFrom = -1: Exit Function

    nProperCapturePoints = bytecode(0) + 1
    nNamedCaptures = bytecode(1)
    ' Todo: can we postpone this until we know that we will definitely need to fill outCaptures?
    With outCaptures
        .nNumberedCaptures = nProperCapturePoints \ 2 - 1
        .nNamedCaptures = bytecode(1)
        If .nNumberedCaptures > 0 Then ReDim .numberedCaptures(0 To .nNumberedCaptures - 1) As StartLengthPair
        If .nNamedCaptures > 0 Then ReDim .namedCaptures(0 To .nNamedCaptures - 1) As Long
    End With

    ' Allocates buffers. Also clears capture frame list properly.
    ' Maybe we should separate the capture frame list from the other buffers.
    NfaAllocateBuffers pool, nProperCapturePoints + nNamedCaptures

    With pool.cflBuffer
        ' Initialize first capture frame
        .topUnused = .frameSize
        .buf(0) = 1 ' initialize reference count to 1
        For i = 1 To .frameSize - 1: .buf(i) = -1: Next
    End With

    ' Set up first thread
    With pool.thrdLists
        With .buf(0)
            .nxt = -1
            ' Match at the supplied offset without the implicit search prefix.
            ' Keep the original input so anchors and boundaries retain their context.
            If matchAt Then
                .pc = bytecode(BYTECODE_IDX_START_ACTUAL)
            Else
                .pc = bytecode(BYTECODE_IDX_START_WITH_PREFIX)
            End If
            .strOffset = 0
            .captureFrame = 0
        End With
    End With

    InitializeInputBuffer inputBuffer, inputStr
    res = NfaRunThreads( _
        outCaptures, pool, bytecode, inputStr, inputBuffer, sp, nProperCapturePoints, _
        nProperCapturePoints + nNamedCaptures, multiline, dotAll _
    )
    If res <> -1 Then
        NfaMatchFrom = res
        Exit Function
    End If

    NfaMatchFrom = -1
End Function

'-------------------------------------------------------
' Function: NfaRunThreads
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outCaptures - see vba-regex
'   pool - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   inputBuffer - see vba-regex
'   sp - see vba-regex
'   nProperCapturePoints - see vba-regex
'   nCapturePoints - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function NfaRunThreads( _
    ByRef outCaptures As CapturesTy, _
    ByRef pool As NfaBuffers, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByRef inputBuffer As InputBufferTy, _
    ByVal sp As Long, _
    ByVal nProperCapturePoints As Long, _
    ByVal nCapturePoints As Long, _
    ByVal multiline As Boolean, _
    ByVal dotAll As Boolean _
) As Long
    ' state variables -> describe matcher state
    Dim pc As Long, strOffset As Long, currentChar As Long, currentCharCanon As Long
    Dim captureFrame As Long
    Dim nextThread As Long
    Dim nextFreeActiveIndex As Long, nextFreeInactiveIndex As Long
    Dim thrdSetActiveRoot As Long, thrdSetInactiveRoot As Long
    Dim activeSwitch As Long ' 0 or 1

    Dim op As Long

    ' used only locally
    Dim c1 As Long, c2 As Long
    Dim aa As Long, bb As Long, mm As Long
    Dim n As Long
    Dim r1 As Long, r2 As Long
    Dim b1 As Boolean, b2 As Boolean
    Dim idx As Long

    ' Todo: Remove!!!
    Const spDelta As Long = 1

    activeSwitch = 0

    captureFrame = -1
    nextThread = 0
    nextFreeActiveIndex = nextThread + 2
    nextFreeInactiveIndex = 1

    ' Clear sets
    thrdSetActiveRoot = -1
    thrdSetInactiveRoot = -1
    pool.thrdSetBuffer.nUsed = 0

    currentChar = PeekBufferCharCode(inputBuffer, inputStr, sp): currentCharCanon = -2
    sp = sp + 1

    GoTo StartLoop

    ' OUTER LOOP: run engine until match or failure

    ' Inner loop: Find the next incomplete active thread, which may be the current one.
    ' When found, exit the loop and start processing the thread.
    ' When no unprocessed active threads are available, exit the loop and switch to
    '   inactive threads.

ContinueWithActive:
        ' Entry point when we definitely switch to another thread from the list of
        '   active threads (i.e. the current thread is definitely complete).

        ' Free capture frame or decrement refcount.
        If pool.cflBuffer.buf(captureFrame) <= 1 Then
            pool.cflBuffer.buf(captureFrame) = _
                pool.cflBuffer.topUnused - pool.cflBuffer.frameSize - captureFrame
            pool.cflBuffer.topUnused = captureFrame
        Else
            pool.cflBuffer.buf(captureFrame) = pool.cflBuffer.buf(captureFrame) - 1
        End If

ContinueWithActiveWithCaptureFrameReused:
        ' Entry point when we definitely switch to another thread from the list of
        '   active threads (i.e. the current thread is definitely complete), yet
        '   the capture frame is being reused.

        If nextThread = -1 Then GoTo ContinueWithInactive

StartLoop:
        With pool.thrdLists.buf(nextThread)
            nextThread = .nxt: pc = .pc: strOffset = .strOffset
            captureFrame = .captureFrame
        End With

ContinueWithCurrent:
        ' Entry point when the current thread is not yet complete:
        '   Check whether current thread has entered a state already seen before.

        If ThreadSetInsert( _
            pool.thrdSetBuffer, thrdSetActiveRoot, pc, strOffset _
        ) Then GoTo StartHandling

        ' State already seen before: Current thread is complete.
        GoTo ContinueWithActive

    ' End of inner loop (find next unprocessed active thread).

    ' Switch to inactive threads.
    ' When the list of inactive threads is empty, there is definitely no match, and
    '   hence exit.
ContinueWithInactive:
        activeSwitch = 1 - activeSwitch
        If nextFreeInactiveIndex < 2 Then
            ' List empty
            NfaRunThreads = -1
            Exit Function
        End If

        ' set marker for inactive
        pool.thrdLists.buf(nextFreeInactiveIndex - 2).nxt = -1

        With pool.thrdLists.buf(activeSwitch)
            nextThread = .nxt: pc = .pc: strOffset = .strOffset
            captureFrame = .captureFrame
        End With

        ' clear sets
        thrdSetActiveRoot = -1: thrdSetInactiveRoot = -1
        pool.thrdSetBuffer.nUsed = 0

        ' clear now inactive list
        nextFreeActiveIndex = nextFreeInactiveIndex
        nextFreeInactiveIndex = 1 - activeSwitch

        currentChar = PeekBufferCharCode(inputBuffer, inputStr, sp): currentCharCanon = -2
        sp = sp + 1

'        Dim dbgStr As String
'        dbgStr = "States in newly active (char: " & currentChar & "): "
'        idx = activeSwitch
'        Do
'            dbgStr = dbgStr & pool.thrdLists.buf(idx).pc & " [ "
'            For c1 = 0 To pool.cflBuffer.frameSize - 1
'                If c1 = 0 Then dbgStr = dbgStr & "*"
'                dbgStr = dbgStr & pool.cflBuffer.buf(pool.thrdLists.buf(idx).captureFrame + c1) & " "
'            Next
'            dbgStr = dbgStr & "] "
'            idx = pool.thrdLists.buf(idx).nxt
'        Loop Until idx = -1
'        Debug.Print dbgStr

        ' The first thread at this input position also needs a visited entry.
        GoTo ContinueWithCurrent

StartHandling:
        op = bytecode(pc): pc = pc + 1

        ' The following statement depends on the numerical values of our constants!
        ' The following comment line serves as a marker enabling us to locate this
        ' line of code by a find:
        ' __REOP_NUMERICAL_VALUES__

        On op And REOP_OPCODE_MASK GoTo _
            L_MATCH, L_CHAR, L_DOT, L_RANGES, L_INVRANGES, _
            L_JUMP, L_SPLIT1, L_SPLIT2, L_SAVE, L_SET_NAMED, _
            InternalError, InternalError, InternalError, L_ASSERT_START, L_ASSERT_END, _
            L_ASSERT_WORD_BOUNDARY, L_ASSERT_NOT_WORD_BOUNDARY, InternalError, _
                InternalError, InternalError, _
            InternalError, InternalError, InternalError, InternalError, _
                InternalError, _
            InternalError, InternalError, InternalError, InternalError, InternalError, _
            InternalError, L_FAIL, L_STRING, InternalError, InternalError, _
            InternalError, L_SPLIT2, L_SPLIT1, ContinueWithCurrent

        GoTo InternalError

L_MATCH:
        If nextFreeInactiveIndex < 2 Then GoTo ExitWithMatch

        ' Cleanup captures for remaining threads
        Do While nextThread <> -1
            With pool.thrdLists.buf(nextThread)
                idx = .captureFrame
                nextThread = .nxt
            End With
            If pool.cflBuffer.buf(idx) <= 1 Then
                pool.cflBuffer.buf(idx) = _
                    pool.cflBuffer.topUnused - pool.cflBuffer.frameSize - idx
                pool.cflBuffer.topUnused = idx
            Else
                pool.cflBuffer.buf(idx) = pool.cflBuffer.buf(idx) - 1
            End If
        Loop

        If ThreadSetInsert(pool.thrdSetBuffer, thrdSetInactiveRoot, pc - 1, strOffset) Then
            ' append to inactive
            If nextFreeInactiveIndex >= pool.thrdLists.Capacity Then
                pool.thrdLists.Capacity = _
                    pool.thrdLists.Capacity + pool.thrdLists.Capacity \ 2
                ReDim Preserve pool.thrdLists.buf( _
                    0 To pool.thrdLists.Capacity - 1 _
                ) As ThreadListEntry
            End If
            With pool.thrdLists.buf(nextFreeInactiveIndex)
                nextFreeInactiveIndex = nextFreeInactiveIndex + 2
                .nxt = nextFreeInactiveIndex: .pc = pc - 1: .strOffset = strOffset
                .captureFrame = captureFrame
            End With
        End If
        GoTo ContinueWithInactive ' We do not consider lower-priority threads anymore.

L_CHAR:
        c1 = bytecode(pc): pc = pc + 1

        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -2 Then _
                currentCharCanon = ReCanonicalizeChar(currentChar)
            c2 = currentCharCanon
        Else
            c2 = currentChar
        End If

        If c1 <> c2 Then GoTo ContinueWithActive

        GoTo AppendToInactiveAndContinueWithActive

L_DOT:
        If currentChar = MATCHER_ENDOFINPUT Then GoTo ContinueWithActive
        If (op - (dotAll And MODIFIER_S_WRITE) And MODIFIER_S_ACTIVE) = 0 Then
            If UnicodeIsLineTerminator(currentChar) Then GoTo ContinueWithActive
        End If

        GoTo AppendToInactiveAndContinueWithActive

L_RANGES:
L_INVRANGES:
        n = bytecode(pc): pc = pc + 1 ' assert: >= 1
        If currentChar = MATCHER_ENDOFINPUT Then GoTo ContinueWithActive
        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -2 Then
                currentCharCanon = ReCanonicalizeChar(currentChar)
            End If
            c1 = currentCharCanon
        Else
            c1 = currentChar
        End If

        aa = pc - 1
        pc = pc + 2 * n
        bb = pc + 1

        ' We are doing a binary search here.
        Do
            mm = aa + 2 * ((bb - aa) \ 4)
            If bytecode(mm) >= c1 Then bb = mm Else aa = mm

            If bb - aa = 2 Then
                ' bb is the first upper bound index s.t. ary(bb)>=v
                ' b1 describes whether the match was successful
                If bb >= pc Then b1 = False Else b1 = bytecode(bb - 1) <= c1
                If ((op And REOP_OPCODE_MASK) = REOP_RANGES) <> b1 Then _
                    GoTo ContinueWithActive
                GoTo AppendToInactiveAndContinueWithActive
            End If
        Loop
        ' unreachable

L_ASSERT_START:
        If sp > 1 Then
            If 0 = (op - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) Then GoTo ContinueWithActive
            c1 = PeekBufferCharCode(inputBuffer, inputStr, sp - 2)
            ' E5 Sections 15.10.2.8, 7.3
            If Not UnicodeIsLineTerminator(c1) Then GoTo ContinueWithActive
        End If
        GoTo ContinueWithCurrent

L_ASSERT_END:
        If currentChar <> MATCHER_ENDOFINPUT Then
            If 0 = (op - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) Then GoTo ContinueWithActive
            If Not UnicodeIsLineTerminator(currentChar) Then GoTo ContinueWithActive
        End If
        GoTo ContinueWithCurrent

L_ASSERT_WORD_BOUNDARY:
L_ASSERT_NOT_WORD_BOUNDARY:
        '
        '  E5 Section 15.10.2.6.  The previous and current character
        '  should -not- be canonicalized as they are now.  However,
        '  canonicalization does not affect the result of IsWordChar()
        '  (which depends on Unicode characters never canonicalizing
        '  into ASCII characters) so this does not matter.
        If sp <= 1 Then
            b1 = False  ' not a wordchar
        Else
            c1 = PeekBufferCharCode(inputBuffer, inputStr, sp - 2)
            b1 = UnicodeReIsWordchar(c1)
        End If
        If sp > inputBuffer.Length Then
            b2 = False ' not a wordchar
        Else
            c1 = PeekBufferCharCode(inputBuffer, inputStr, sp - 1)
            b2 = UnicodeReIsWordchar(c1)
        End If

        If ((op And REOP_OPCODE_MASK) = REOP_ASSERT_WORD_BOUNDARY) = (b1 = b2) Then GoTo ContinueWithActive
        GoTo ContinueWithCurrent

L_JUMP:
        n = bytecode(pc): pc = pc + 1
        pc = pc + n: strOffset = 0
        GoTo ContinueWithCurrent

L_SPLIT1:
        ' split1: prefer direct execution (no jump)
        n = bytecode(pc): pc = pc + 1
        c1 = pc: c2 = pc + n
        GoTo SplitCommon

L_SPLIT2:
        ' split2: prefer jump execution (not direct)
        n = bytecode(pc): pc = pc + 1
        c1 = pc + n: c2 = pc
        GoTo SplitCommon

SplitCommon:
        ' takes c1 and c2 as "parameters"

        ' append to active
        If nextFreeActiveIndex >= pool.thrdLists.Capacity Then
            pool.thrdLists.Capacity = _
                pool.thrdLists.Capacity + pool.thrdLists.Capacity \ 2
            ReDim Preserve pool.thrdLists.buf(0 To pool.thrdLists.Capacity - 1) _
                As ThreadListEntry
        End If
        With pool.thrdLists.buf(nextFreeActiveIndex)
            .nxt = nextThread: .pc = c2: .strOffset = 0
            .captureFrame = captureFrame
            nextThread = nextFreeActiveIndex
            nextFreeActiveIndex = nextFreeActiveIndex + 2
        End With
        ' Increase refcount for capture frame
        pool.cflBuffer.buf(captureFrame) = pool.cflBuffer.buf(captureFrame) + 1

        pc = c1
        GoTo ContinueWithCurrent

L_SAVE:
        idx = bytecode(pc): pc = pc + 1
        If idx >= nCapturePoints Then GoTo InternalError
        If pool.cflBuffer.buf(captureFrame) > 1 Then
            SwitchToDuplicateCaptureFrame pool.cflBuffer, captureFrame
        End If
        pool.cflBuffer.buf(captureFrame + 1 + idx) = sp - 1
        GoTo ContinueWithCurrent

L_SET_NAMED:
        r1 = bytecode(pc): pc = pc + 1
        If r1 >= nCapturePoints Then GoTo InternalError
        r2 = bytecode(pc): pc = pc + 1
        If pool.cflBuffer.buf(captureFrame) > 1 Then
            SwitchToDuplicateCaptureFrame pool.cflBuffer, captureFrame
        End If
        pool.cflBuffer.buf(captureFrame + 1 + nProperCapturePoints + r1) = r2
        GoTo ContinueWithCurrent

L_FAIL:
        GoTo ContinueWithActive

L_STRING:
        ' pc points to successor of REOP_STRING, since we had a GetBc call before
        c1 = bytecode(pc + 1 + strOffset)

        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -2 Then _
                currentCharCanon = ReCanonicalizeChar(currentChar)
            c2 = currentCharCanon
        Else
            c2 = currentChar
        End If

        If c1 <> c2 Then GoTo ContinueWithActive

        c1 = bytecode(pc) ' string length
        If strOffset + 1 = c1 Then ' reached end of string
            pc = pc + 1 + c1: strOffset = 0
        Else
            pc = pc - 1: strOffset = strOffset + 1
        End If
        GoTo AppendToInactiveAndContinueWithActive

AppendToInactiveAndContinueWithActive:
        If ThreadSetInsert(pool.thrdSetBuffer, thrdSetInactiveRoot, pc, strOffset) Then
            ' append to inactive
            If nextFreeInactiveIndex > UBound(pool.thrdLists.buf) Then
                pool.thrdLists.Capacity = _
                    pool.thrdLists.Capacity + pool.thrdLists.Capacity \ 2
                ReDim Preserve pool.thrdLists.buf(0 To pool.thrdLists.Capacity - 1) _
                    As ThreadListEntry
            End If
            With pool.thrdLists.buf(nextFreeInactiveIndex)
                nextFreeInactiveIndex = nextFreeInactiveIndex + 2
                .nxt = nextFreeInactiveIndex: .pc = pc: .strOffset = strOffset
                .captureFrame = captureFrame
            End With
        Else
            ' No queued thread took ownership of this capture-frame reference.
            GoTo ContinueWithActive
        End If
        GoTo ContinueWithActiveWithCaptureFrameReused

    ' END LOOP

ExitWithMatch:
    CopyCaptures pool.cflBuffer.buf, captureFrame + 1, outCaptures
    NfaRunThreads = outCaptures.entireMatch.start + outCaptures.entireMatch.Length - 1
    Exit Function

InternalError:
    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR
End Function

'-------------------------------------------------------
' Function: DfaStateStructureInitialize
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Variant - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexDfaMatcher ----
Private Function DfaStateStructureInitialize( _
    ByRef stateStruct As StateStructure, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
)
    ' A structure belongs to one compiled regex. Initialize it again before using
    ' different bytecode or changing the global modifiers.
    With stateStruct
        .transitionTablePrime = 4093
        .transitionTableCapacity = DFA_TRANSITION_TABLE_CAPACITY
        .stateHashTableMask = DFA_STATE_TABLE_CAPACITY - 1
        .stateListsBuffer.Length = 0
        .nextFreeStateId = 1
        .transitionTableCount = 0
        .literal.isInitialized = False
        .literal.isLiteral = False
        .literal.text = vbNullString
        .tablesInitialized = False
        .dotAll = dotAll
        .multiline = multiline
    End With
End Function

'-------------------------------------------------------
' Sub: InitializeTables
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub InitializeTables(ByRef stateStruct As StateStructure)
    With stateStruct
        ReDim .stateHashTable(0 To .stateHashTableMask) As StateHashTableEntry
        ReDim .stateListPtrs(0 To .stateHashTableMask + 1) As Long
        ReDim .transitionTable(0 To .transitionTableCapacity - 1) As TransitionTableEntry
        .tablesInitialized = True
    End With
End Sub

'-------------------------------------------------------
' Sub: ClearCache
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ClearCache(ByRef stateStruct As StateStructure)
    Dim i As Long
    With stateStruct
        .nextFreeStateId = 1
        .transitionTableCount = 0
        .stateListsBuffer.Length = 0
        ' Only occupancy markers need clearing. Keep allocations in place; VB6
        ' may still hold references to these arrays during the active scan.
        For i = 0 To .stateHashTableMask
            .stateHashTable(i).statePtr = 0
        Next
        For i = 0 To .transitionTableCapacity - 1
            .transitionTable(i).sourceStateId = 0
        Next
    End With
End Sub

'-------------------------------------------------------
' Sub: ClearCacheKeepingState
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'   p - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub ClearCacheKeepingState(ByRef stateStruct As StateStructure, ByRef p As Long)
    Dim i As Long, n As Long
    With stateStruct.stateListsBuffer
        n = .Length - p
        For i = 0 To n - 1
            .Buffer(i) = .Buffer(p + i)
        Next
    End With
    ClearCache stateStruct
    stateStruct.stateListsBuffer.Length = n
    p = 0
End Sub

'-------------------------------------------------------
' Function: DfaFindMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outEntireMatch - see vba-regex
'   stateStruct - see vba-regex
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   matchFrom - see vba-regex
'   finishEagerly - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function DfaFindMatch( _
    ByRef outEntireMatch As StartLengthPair, _
    ByRef stateStruct As StateStructure, _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal matchFrom As Long, _
    ByVal finishEagerly As Boolean _
) As Boolean
    ' Eager mode stops as soon as a branch accepts. Normal mode observes
    ' alternative and quantifier priority; both recover the leftmost start for
    ' the chosen endpoint.
    Dim endMatch As Long, lastMatch As Long, mode As DfaMode, pc As Long, anchorOp As Long
    Dim inputBuffer As InputBufferTy

    If matchFrom < 1 Then GoTo NoMatch
    If matchFrom - 1 > Len(inputStr) Then GoTo NoMatch
    If Not stateStruct.literal.isInitialized Then _
        InitializeLiteralMatcher stateStruct.literal, bytecode
    If stateStruct.literal.isLiteral Then
        DfaFindMatch = LiteralFindMatch( _
            outEntireMatch, stateStruct.literal, inputStr, matchFrom, stateStruct.multiline)
        Exit Function
    End If
    pc = bytecode(BYTECODE_IDX_START_WITH_PREFIX)
    anchorOp = LeadingStartAnchor(bytecode)
    If anchorOp <> 0 Then
        If (anchorOp - (stateStruct.multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) = 0 Then
            If matchFrom <> 1 Then GoTo NoMatch
            pc = bytecode(BYTECODE_IDX_START_ACTUAL)
        End If
    End If
    InitializeInputBuffer inputBuffer, inputStr
    If finishEagerly Then mode = DFA_MODE_FINISH_EAGERLY Else mode = DFA_MODE_NORMAL

    DfaRunThreads _
        lastMatch, _
        stateStruct, bytecode, _
        pc, inputStr, inputBuffer, matchFrom - 1, 1, Len(inputStr) + 1, mode

    If lastMatch = -1 Then GoTo NoMatch

    endMatch = lastMatch

    DfaRunThreads _
        lastMatch, _
        stateStruct, bytecode, _
        bytecode(BYTECODE_IDX_START_DFA_BW_RUN), _
        inputStr, inputBuffer, endMatch, -1, matchFrom - 2, DFA_MODE_EXTENSIVE

    If lastMatch < matchFrom - 1 Then GoTo NoMatch

    With outEntireMatch
        .start = lastMatch + 1: .Length = endMatch - lastMatch
    End With
    DfaFindMatch = True
    Exit Function

NoMatch:
    With outEntireMatch: .start = 0: .Length = 0: End With
    DfaFindMatch = False
End Function

'-------------------------------------------------------
' Function: DfaMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   finishEagerly - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function DfaMatch( _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal finishEagerly As Boolean, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Long
    DfaMatch = DfaMatchFrom( _
        bytecode, inputStr, 0, False, finishEagerly, _
        multiline:=multiline, dotAll:=dotAll _
    )
End Function

'-------------------------------------------------------
' Function: DfaMatchFrom
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   bytecode - see vba-regex
'   inputStr - see vba-regex
'   sp - see vba-regex
'   bwMatch - see vba-regex
'   finishEagerly - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function DfaMatchFrom( _
    ByRef bytecode() As Long, _
    ByRef inputStr As String, _
    ByVal sp As Long, _
    ByVal bwMatch As Boolean, _
    ByVal finishEagerly As Boolean, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Long
    Dim stateStruct As StateStructure
    Dim pc As Long, spDelta As Long, spLast As Long, mode As DfaMode
    Dim lastMatch As Long, slp As StartLengthPair, anchorOp As Long
    Dim inputBuffer As InputBufferTy

    If sp < 0 Then DfaMatchFrom = -1: Exit Function
    If sp > Len(inputStr) Then DfaMatchFrom = -1: Exit Function

    DfaStateStructureInitialize stateStruct, multiline:=multiline, dotAll:=dotAll

    If bwMatch Then
        spDelta = -1
        spLast = -1
        pc = bytecode(BYTECODE_IDX_START_DFA_BW_RUN)
    Else
        spDelta = 1
        spLast = Len(inputStr) + 1
        pc = bytecode(BYTECODE_IDX_START_WITH_PREFIX)
    End If

    If pc < 0 Then Err.Raise REGEX_ERR_UNSUPPORTED
    If Not bwMatch Then
        InitializeLiteralMatcher stateStruct.literal, bytecode
        If stateStruct.literal.isLiteral Then
            If LiteralFindMatch(slp, stateStruct.literal, inputStr, sp + 1, multiline) Then
                DfaMatchFrom = slp.start + slp.Length - 1
            Else
                DfaMatchFrom = -1
            End If
            Exit Function
        End If
        anchorOp = LeadingStartAnchor(bytecode)
        If anchorOp <> 0 Then
            If (anchorOp - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) = 0 Then
                If sp <> 0 Then DfaMatchFrom = -1: Exit Function
                pc = bytecode(BYTECODE_IDX_START_ACTUAL)
            End If
        End If
    End If
    InitializeInputBuffer inputBuffer, inputStr
    If finishEagerly Then mode = DFA_MODE_FINISH_EAGERLY Else mode = DFA_MODE_NORMAL
    DfaRunThreads _
        lastMatch, stateStruct, bytecode, pc, inputStr, inputBuffer, sp, spDelta, spLast, mode
    DfaMatchFrom = lastMatch
End Function

'-------------------------------------------------------
' Function: TransitionTableLookup
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outStateId1 - see vba-regex
'   stateStruct - see vba-regex
'   stateId0 - see vba-regex
'   currentChar - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function TransitionTableLookup( _
    ByRef outStateId1 As Long, _
    ByRef stateStruct As StateStructure, _
    ByVal stateId0 As Long, _
    ByVal currentChar As Long _
) As Boolean
    ' Look up (state0, currentChar) in the transition table.
    ' Return true, if transition was found. In that case, outStateId1 is set to the
    ' stateId of the target.
    Dim i As Long, invStateId0 As Long, h As Long, hp As Long, mask As Long

    With stateStruct
        invStateId0 = Not stateId0

        ' Remember to adjust the hash function in TransitionTableInsert as well
        ' if you make changes here!
        h = (stateId0 And &H7FFF0000) Xor ((stateId0 And &HFFFF&) * &H1022&) _
            Xor ((currentChar And &HFFFF&) * &H4081&)
        hp = h Mod .transitionTablePrime

        i = hp
        mask = .transitionTableCapacity - 1
        Do
            With .transitionTable(i)
                If .sourceStateId = 0 Then TransitionTableLookup = False: Exit Function
                If .sourceStateId <> invStateId0 Then GoTo ContinueLoop
                If .charCode <> currentChar Then GoTo ContinueLoop
                outStateId1 = .targetStateId
                TransitionTableLookup = True
                Exit Function
            End With
ContinueLoop:
            i = (i + 1) And mask
        Loop
    End With
End Function

'-------------------------------------------------------
' Sub: TransitionTableInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'   stateId0 - see vba-regex
'   charCode - see vba-regex
'   stateId1 - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub TransitionTableInsert( _
    ByRef stateStruct As StateStructure, _
    ByVal stateId0 As Long, _
    ByVal charCode As Long, _
    ByVal stateId1 As Long _
)
    ' Called only below the load limit; at least one slot is always empty.

    Dim i As Long, invStateId0 As Long, h As Long, hp As Long, tmp As Long, _
        mask As Long
    Dim entry As TransitionTableEntry, tmpEntry As TransitionTableEntry

    invStateId0 = Not stateId0
    With stateStruct
        ' Remember to adjust the hash function in TransitionTableLookup as well
        ' if you make changes here!
        h = (stateId0 And &H7FFF0000) Xor ((stateId0 And &HFFFF&) * &H1022&) _
            Xor ((charCode And &HFFFF&) * &H4081&)
        hp = h Mod .transitionTablePrime

        With entry
            .hashRank = 0
            .sourceStateId = invStateId0
            .charCode = charCode
            .targetStateId = stateId1
        End With

        i = hp
        mask = .transitionTableCapacity - 1
        Do
            tmp = .transitionTable(i).sourceStateId
            If tmp = 0 Then
                ' Add entry and exit
                .transitionTable(i) = entry
                .transitionTableCount = .transitionTableCount + 1
                Exit Sub
            ElseIf tmp = entry.sourceStateId Then
                If .transitionTable(i).charCode = entry.charCode Then Exit Sub
            End If

            If .transitionTable(i).hashRank < entry.hashRank Then
                tmpEntry = .transitionTable(i)
                .transitionTable(i) = entry
                entry = tmpEntry
            End If

            entry.hashRank = entry.hashRank + 1
            i = (i + 1) And mask
        Loop
    End With
End Sub

'-------------------------------------------------------
' Sub: StateHashTableInsert
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   stateStruct - see vba-regex
'   context - see vba-regex
'   inOutP - see vba-regex
'   outStateId - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' States contain an ordered sequence, not an unordered subset. The context
' distinguishes scan direction and exhaustive reverse matching. Eager and normal
' matching share transitions because their state construction is identical.
Private Sub StateHashTableInsert( _
    ByRef stateStruct As StateStructure, _
    ByVal context As Long, _
    ByRef inOutP As Long, _
    ByRef outStateId As Long _
)
    Dim i As Long, j As Long, p As Long, n As Long, stateHash As Long, bucketHash As Long
    With stateStruct
        n = .stateListsBuffer.Buffer(inOutP + 1)
        stateHash = context
        For j = inOutP + 2 To inOutP + 1 + n
            ' Rotate a 31-bit hash, then mix in the next serialized word.
            ' All intermediate values fit in a signed VBA Long.
            stateHash = ((stateHash And &HFF&) * &H800000&) Or (stateHash \ &H100&)
            stateHash = stateHash Xor .stateListsBuffer.Buffer(j)
        Next

        ' Mix both halves before selecting low bucket bits. The product stays
        ' below 2^31: 65535 * 25173 = 1649712555. Keep the full fingerprint.
        bucketHash = (stateHash Xor (stateHash \ &H10000&)) And &HFFFF&
        i = ((bucketHash * &H6255&) \ &H20&) And .stateHashTableMask
        Do
            p = .stateHashTable(i).statePtr
            If p = 0 Then Exit Do
            p = Not p
            If .stateHashTable(i).hash <> stateHash Then GoTo NextEntry
            If .stateHashTable(i).context <> context Then GoTo NextEntry
            If .stateListsBuffer.Buffer(p + 1) <> n Then GoTo NextEntry
            For j = 0 To n - 1
                If .stateListsBuffer.Buffer(p + 2 + j) <> _
                    .stateListsBuffer.Buffer(inOutP + 2 + j) Then GoTo NextEntry
            Next

            .stateListsBuffer.Length = inOutP ' discard the duplicate candidate
            inOutP = p
            outStateId = .stateListsBuffer.Buffer(p)
            Exit Sub
NextEntry:
            i = (i + 1) And .stateHashTableMask
        Loop

        With .stateHashTable(i)
            .hash = stateHash
            .context = context
            .statePtr = Not inOutP ' zero denotes an empty slot, including at p = 0
        End With
        outStateId = .nextFreeStateId
        .stateListsBuffer.Buffer(inOutP) = outStateId
        .stateListPtrs(outStateId) = inOutP
        .nextFreeStateId = outStateId + 1
    End With
End Sub

'-------------------------------------------------------
' Sub: DfaRunThreads
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   outLastMatch - see vba-regex
'   stateStruct - see vba-regex
'   bytecode - see vba-regex
'   pc - see vba-regex
'   inputStr - see vba-regex
'   inputBuffer - see vba-regex
'   sp - see vba-regex
'   spDelta - see vba-regex
'   spLast - see vba-regex
'   mode - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub DfaRunThreads( _
    ByRef outLastMatch As Long, _
    ByRef stateStruct As StateStructure, _
    ByRef bytecode() As Long, _
    ByVal pc As Long, _
    ByRef inputStr As String, _
    ByRef inputBuffer As InputBufferTy, _
    ByVal sp As Long, _
    ByVal spDelta As Long, _
    ByVal spLast As Long, _
    ByVal mode As DfaMode _
)
    Dim stack As ArrayBuffer
    Dim n0 As Long, p0 As Long, q0 As Long, i0 As Long
    Dim pp1 As Long, stateId0 As Long, stateId1 As Long, strOffset As Long, op As Long
    Dim spEndOfInput As Long, finishMask As Long
    Dim lastMatch As Long, action As Long, context As Long
    Dim assertExpect As Long
    Dim currentChar As Long, currentCharCanon As Long, byteOffset As Long
    Dim windowByteLength As Long, inputPosition As Long
    Dim thrdSetActiveRoot As Long, thrdSetInactiveRoot As Long
    Dim thrdSetBuffer As ThreadSetBuffer

    ' Temporaries
    Dim c1 As Long, c2 As Long, n As Long, aa As Long, bb As Long, mm As Long
    Dim b1 As Boolean

    Const DEFAULT_MINIMUM_THREADLIST_CAPACITY = 16
    If Not stateStruct.tablesInitialized Then InitializeTables stateStruct
    With thrdSetBuffer
        .Capacity = 2 * DEFAULT_MINIMUM_THREADLIST_CAPACITY
        ReDim .buf(0 To .Capacity - 1) As ThreadSetNode
    End With

    If mode = DFA_MODE_FINISH_EAGERLY Then
        finishMask = ACTION_FINISH Or ACTION_SET_LAST_MATCH_CUR Or ACTION_SET_LAST_MATCH_PREV
    Else
        finishMask = ACTION_FINISH
    End If
    context = (mode And DFA_MODE_EXTENSIVE) - (spDelta < 0)
    lastMatch = -1

    If spDelta > 0 Then
        spEndOfInput = inputBuffer.Length + 1
        If sp = 0 Then
            currentChar = -2
        Else
            currentChar = PeekBufferCharCode(inputBuffer, inputStr, sp - 1, spDelta)
        End If
    Else
        spEndOfInput = -1
        If sp = inputBuffer.Length Then
            currentChar = -2
        Else
            currentChar = PeekBufferCharCode(inputBuffer, inputStr, sp, spDelta)
        End If
    End If
    currentCharCanon = -3
    byteOffset = 2 * (sp - 1 - (spDelta < 0) - inputBuffer.windowStart)
    windowByteLength = 2 * (inputBuffer.windowEnd - inputBuffer.windowStart)

    thrdSetActiveRoot = -1: thrdSetInactiveRoot = -1: thrdSetBuffer.nUsed = 0
    p0 = 0: i0 = 0: q0 = 0
    stateId0 = 0
    strOffset = 0
    action = 0
    pp1 = stateStruct.stateListsBuffer.Length
    AppendUnspecified stateStruct.stateListsBuffer, 2
    GoTo CreateClosureFromCurrent

ContinueWithNextChar:
    If sp = spLast Then GoTo Finished
    sp = sp + spDelta
    byteOffset = byteOffset + 2 * spDelta
    If sp = spEndOfInput Then
        currentChar = -1
    Else
        ' Forward sp identifies the boundary after the character; backward sp
        ' identifies its zero-based index. Each UTF-16 code unit uses two bytes.
        If byteOffset < 0 Or byteOffset >= windowByteLength Then
            inputPosition = sp - 1 - (spDelta < 0)
            RefillInputBuffer inputBuffer, inputStr, inputPosition, spDelta
            byteOffset = 2 * (inputPosition - inputBuffer.windowStart)
            windowByteLength = 2 * (inputBuffer.windowEnd - inputBuffer.windowStart)
        End If
        currentChar = CLng(inputBuffer.bytes(byteOffset)) Or (CLng(inputBuffer.bytes(byteOffset + 1)) * 256&)
    End If
    currentCharCanon = -3
    action = 0

    ' At a caller-imposed reverse bound we inspect the adjacent character for
    ' assertions, but must not consume it. Such an edge depends on the bound.
    If sp <> spLast Then
        If TransitionTableLookup(stateId1, stateStruct, stateId0, currentChar) Then
            action = stateId1 And ACTION_MASK
            stateId0 = stateId1 And Not ACTION_MASK
            GoTo ApplyAction
        End If
    End If

    stack.Length = 0
    thrdSetActiveRoot = -1: thrdSetInactiveRoot = -1: thrdSetBuffer.nUsed = 0

    p0 = stateStruct.stateListPtrs(stateId0)
    n0 = stateStruct.stateListsBuffer.Buffer(p0 + 1)
    q0 = p0 + 2 + n0

    i0 = p0 + 2

    pp1 = stateStruct.stateListsBuffer.Length
    AppendUnspecified stateStruct.stateListsBuffer, 2

ContinueWithNextInState:
        If i0 >= q0 Then GoTo StateComplete
        pc = stateStruct.stateListsBuffer.Buffer(i0)
        i0 = i0 + 1
        strOffset = 0

ContinueWithPc:
        op = bytecode(pc)

        ' The following statement depends on the numerical values of our constants!
        ' The following comment line serves as a marker enabling us to locate this
        ' line of code by a find:
        ' __REOP_NUMERICAL_VALUES__

        On op And REOP_OPCODE_MASK GoTo _
            L_MATCH, L_CHAR, L_DOT, L_RANGES, L_INVRANGES, _
            CreateClosureFromCurrent, CreateClosureFromCurrent, _
                CreateClosureFromCurrent, CreateClosureFromCurrent, _
                CreateClosureFromCurrent, _
            InternalError, InternalError, InternalError, _
                CreateClosureFromCurrent, CreateClosureFromCurrent, _
            CreateClosureFromCurrent, CreateClosureFromCurrent, _
                InternalError, InternalError, InternalError, _
            InternalError, InternalError, InternalError, InternalError, _
                InternalError, _
            InternalError, InternalError, InternalError, InternalError, _
                InternalError, _
            InternalError, CreateClosureFromCurrent, L_STRING, L_PERFORM_ASSERT, _
            L_MATCH_PREV, L_MATCH_OLD, CreateClosureFromCurrent, _
            CreateClosureFromCurrent, CreateClosureFromCurrent

        GoTo InternalError

L_MATCH:
        action = action Or ACTION_SET_LAST_MATCH_CUR
        If mode = DFA_MODE_EXTENSIVE Then GoTo ContinueWithNextInState
        GoTo L_MATCH_OLD

L_MATCH_PREV:
        action = action Or ACTION_SET_LAST_MATCH_PREV
        If mode = DFA_MODE_EXTENSIVE Then GoTo ContinueWithNextInState
        ' else fallthrough

L_MATCH_OLD:
        GoTo LastBranchCompleteDueToMatch

L_CHAR:
        If sp = spLast Then GoTo ContinueWithNextInState
        pc = pc + 1: c1 = bytecode(pc)

        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -3 Then _
                currentCharCanon = ReCanonicalizeChar(currentChar)
            c2 = currentCharCanon
        Else
            c2 = currentChar
        End If

        If c1 <> c2 Then GoTo ContinueWithNextInState

        pc = pc + 1
        GoTo CreateClosureFromCurrent

L_DOT:
        If sp = spLast Then GoTo ContinueWithNextInState
        If currentChar = MATCHER_ENDOFINPUT Then GoTo ContinueWithNextInState
        If 0 = ( _
            op - (stateStruct.dotAll And MODIFIER_S_WRITE) And _
            MODIFIER_S_ACTIVE _
        ) Then
            If UnicodeIsLineTerminator(currentChar) Then GoTo ContinueWithNextInState
        End If

        pc = pc + 1
        GoTo CreateClosureFromCurrent

L_RANGES:
L_INVRANGES:
        If sp = spLast Then GoTo ContinueWithNextInState
        pc = pc + 1
        n = bytecode(pc) ' assert: >= 1
        If currentChar = MATCHER_ENDOFINPUT Then GoTo ContinueWithNextInState
        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -3 Then
                currentCharCanon = ReCanonicalizeChar(currentChar)
            End If
            c1 = currentCharCanon
        Else
            c1 = currentChar
        End If

        ' We are performing a binary search here.
        ' aa points to the upper bound of element -1 (if the first element is eleent
        ' number 0) and bb points to the upper bound of element n (if the last
        ' element is number n-1).
        ' Hence bb - aa = 2 * (n + 1).
        ' This works, but it could be done more efficently.
        aa = pc
        pc = pc + 2 * n + 1
        bb = pc + 1

        Do
            mm = aa + 2 * ((bb - aa) \ 4)
            If bytecode(mm) >= c1 Then bb = mm Else aa = mm

            If bb - aa = 2 Then
                ' bb is the first upper bound index s.t. ary(bb)>=v
                ' b1 describes whether the match was successful
                If bb >= pc Then b1 = False Else b1 = bytecode(bb - 1) <= c1
                If ((op And REOP_OPCODE_MASK) = REOP_RANGES) <> b1 Then _
                    GoTo ContinueWithNextInState
                GoTo CreateClosureFromCurrent
            End If
        Loop
        ' unreachable

L_STRING:
        strOffset = stateStruct.stateListsBuffer.Buffer(i0)
        i0 = i0 + 1

        If sp = spLast Then GoTo ContinueWithNextInState

        c1 = bytecode(pc + 2 + strOffset)

        If op And MODIFIER_I_ACTIVE Then
            If currentCharCanon = -3 Then _
                currentCharCanon = ReCanonicalizeChar(currentChar)
            c2 = currentCharCanon
        Else
            c2 = currentChar
        End If

        If c1 <> c2 Then GoTo ContinueWithNextInState

        c1 = bytecode(pc + 1) ' string length
        If strOffset + 1 = c1 Then ' reached end of string
            pc = pc + 2 + c1: strOffset = 0
            GoTo CreateClosureFromCurrent
        End If

        strOffset = strOffset + 1

        ' The following is the same as BranchComplete, but with
        ' both pc and strOffset being added to the state
        assertExpect = DFA_ASSERT_ALL
        If ThreadSetVisitConditions(thrdSetBuffer, thrdSetInactiveRoot, pc, strOffset, assertExpect) Then
            AppendTwo stateStruct.stateListsBuffer, pc, strOffset
        End If
        GoTo ContinueWithNextInState

L_PERFORM_ASSERT:
    c1 = stateStruct.stateListsBuffer.Buffer(i0): i0 = i0 + 1
    pc = stateStruct.stateListsBuffer.Buffer(i0): i0 = i0 + 1
    If currentChar = MATCHER_ENDOFINPUT Then
        c2 = DFA_ASSERT_EXPECT_EOI
    ElseIf UnicodeReIsWordchar(currentChar) Then
        c2 = DFA_ASSERT_EXPECT_WORDCHAR
    ElseIf UnicodeIsLineTerminator(currentChar) Then
        c2 = DFA_ASSERT_EXPECT_LINE_TERMINATOR
    Else
        c2 = DFA_ASSERT_EXPECT_OTHER
    End If
    If (c1 And c2) = 0 Then
        i0 = i0 - ((bytecode(pc) And REOP_OPCODE_MASK) = REOP_STRING)
        GoTo ContinueWithNextInState
    End If
    GoTo ContinueWithPc

    ' unreachable

CreateClosureFromCurrent:
    assertExpect = DFA_ASSERT_ALL
    GoTo CreateClosureContinue

CreateClosureFromStack:
        If stack.Length = 0 Then GoTo ContinueWithNextInState
        stack.Length = stack.Length - 2
        assertExpect = stack.Buffer(stack.Length)
        pc = stack.Buffer(stack.Length + 1)

CreateClosureContinue:
        If assertExpect = 0 Then GoTo CreateClosureFromStack
        If Not ThreadSetVisitConditions( _
            thrdSetBuffer, thrdSetActiveRoot, pc, strOffset, assertExpect _
        ) Then GoTo CreateClosureFromStack

        op = bytecode(pc)

        ' The following statement depends on the numerical values of our constants!
        ' The following comment line serves as a marker enabling us to locate this
        ' line of code by a find:
        ' __REOP_NUMERICAL_VALUES__

        On op And REOP_OPCODE_MASK GoTo _
            BranchCompleteWithMatch, BranchComplete, BranchComplete, BranchComplete, BranchComplete, _
            L_JUMP, L_SPLIT1, L_SPLIT2, L_SAVE, L_SET_NAMED, _
            InternalError, InternalError, InternalError, L_ASSERT_START, L_ASSERT_END, _
            L_ASSERT_WORD_BOUNDARY, L_ASSERT_NOT_WORD_BOUNDARY, InternalError, _
                InternalError, InternalError, _
            InternalError, InternalError, InternalError, InternalError, _
                InternalError, _
            InternalError, InternalError, InternalError, InternalError, InternalError, _
            InternalError, L_FAIL, BranchComplete, InternalError, InternalError, _
                InternalError, L_SPLIT2, L_SPLIT1, L_LOOP_INIT

        GoTo InternalError

L_LOOP_INIT:
        pc = pc + 1
        GoTo CreateClosureContinue

L_JUMP:
        pc = pc + 1
        n = bytecode(pc)
        pc = pc + n + 1
        GoTo CreateClosureContinue

L_SPLIT1:
        ' split1: prefer direct execution (no jump)
        pc = pc + 1
        n = bytecode(pc)
        c1 = pc + 1: c2 = pc + 1 + n
        GoTo SplitCommon

L_SPLIT2:
        ' split2: prefer jump execution (not direct)
        pc = pc + 1
        n = bytecode(pc)
        c1 = pc + 1 + n: c2 = pc + 1
        GoTo SplitCommon

SplitCommon:
        ' takes c1 and c2 as "parameters"

        AppendTwo stack, assertExpect, c2
        pc = c1
        GoTo CreateClosureContinue

L_SAVE:
        pc = pc + 2
        GoTo CreateClosureContinue

L_SET_NAMED:
        pc = pc + 3
        GoTo CreateClosureContinue

L_FAIL:
        GoTo CreateClosureFromStack

L_ASSERT_START:
        pc = pc + 1
        If 0 = ( _
            op - (stateStruct.multiline And MODIFIER_M_WRITE) And _
            MODIFIER_M_ACTIVE _
        ) Then
            If spDelta < 0 Then
                assertExpect = assertExpect And DFA_ASSERT_EXPECT_EOI
                GoTo CreateClosureContinue
            ElseIf currentChar = -2 Then
                GoTo CreateClosureContinue
            Else
                GoTo CreateClosureFromStack
            End If
        Else
            If spDelta < 0 Then
                assertExpect = assertExpect And (DFA_ASSERT_EXPECT_LINE_TERMINATOR Or DFA_ASSERT_EXPECT_EOI)
                GoTo CreateClosureContinue
            ElseIf currentChar = -2 Then
                GoTo CreateClosureContinue
            ElseIf UnicodeIsLineTerminator(currentChar) Then
                GoTo CreateClosureContinue
            Else
                GoTo CreateClosureFromStack
            End If
        End If

L_ASSERT_END:
        pc = pc + 1
        If 0 = ( _
            op - (stateStruct.multiline And MODIFIER_M_WRITE) And _
            MODIFIER_M_ACTIVE _
        ) Then
            If spDelta > 0 Then
                assertExpect = assertExpect And DFA_ASSERT_EXPECT_EOI
                GoTo CreateClosureContinue
            ElseIf currentChar = -2 Then
                GoTo CreateClosureContinue
            Else
                GoTo CreateClosureFromStack
            End If
        Else
            If spDelta > 0 Then
                assertExpect = assertExpect And (DFA_ASSERT_EXPECT_LINE_TERMINATOR Or DFA_ASSERT_EXPECT_EOI)
                GoTo CreateClosureContinue
            ElseIf currentChar = -2 Then
                GoTo CreateClosureContinue
            ElseIf UnicodeIsLineTerminator(currentChar) Then
                GoTo CreateClosureContinue
            Else
                GoTo CreateClosureFromStack
            End If
        End If

L_ASSERT_WORD_BOUNDARY:
        If UnicodeReIsWordchar(currentChar) Then
            assertExpect = assertExpect And DFA_ASSERT_EXPECT_NOT_WORDCHAR
        Else
            assertExpect = assertExpect And DFA_ASSERT_EXPECT_WORDCHAR
        End If
        pc = pc + 1
        GoTo CreateClosureContinue

L_ASSERT_NOT_WORD_BOUNDARY:
        If UnicodeReIsWordchar(currentChar) Then
            assertExpect = assertExpect And DFA_ASSERT_EXPECT_WORDCHAR
        Else
            assertExpect = assertExpect And DFA_ASSERT_EXPECT_NOT_WORDCHAR
        End If
        pc = pc + 1
        GoTo CreateClosureContinue

BranchCompleteWithMatch:
        If assertExpect <> DFA_ASSERT_ALL Then
            pc = BYTECODE_IDX_REOP_MATCH_PREV
            GoTo BranchComplete
        End If

        action = action Or ACTION_SET_LAST_MATCH_CUR
        If mode = DFA_MODE_EXTENSIVE Then GoTo CreateClosureFromStack
        ' else fallthrough

LastBranchCompleteDueToMatch:
        pc = BYTECODE_IDX_REOP_MATCH_OLD
        ThreadSetInsert thrdSetBuffer, thrdSetInactiveRoot, _
            BYTECODE_IDX_REOP_MATCH_OLD, 0
        AppendLong stateStruct.stateListsBuffer, _
            BYTECODE_IDX_REOP_MATCH_OLD
        If stateStruct.stateListsBuffer.Length = pp1 + 3 Then _
            action = action Or ACTION_FINISH

        GoTo StateComplete

BranchComplete:
        ' Serialize the remaining categories, not the already-covered ones.
        ' The mask is part of the ordered state and therefore of its cache key.
        If ThreadSetVisitConditions(thrdSetBuffer, thrdSetInactiveRoot, pc, 0, assertExpect) Then
            If assertExpect <> DFA_ASSERT_ALL Then
                AppendThree stateStruct.stateListsBuffer, _
                    BYTECODE_IDX_REOP_PERFORM_ASSERT, assertExpect, pc
            Else
                AppendLong stateStruct.stateListsBuffer, pc
            End If
            If (op And REOP_OPCODE_MASK) = REOP_STRING Then
                AppendLong stateStruct.stateListsBuffer, 0
            End If
        End If
        GoTo CreateClosureFromStack

StateComplete:
    n = stateStruct.stateListsBuffer.Length - pp1 - 2
    If n = 0 Then action = action Or ACTION_FINISH

    stateStruct.stateListsBuffer.Buffer(pp1 + 1) = n
    ' Flush only after constructing the target. The source is no longer needed,
    ' so keeping the target is sufficient to continue without rescanning input.
    With stateStruct
        b1 = .nextFreeStateId > (.stateHashTableMask + 1) * 3 \ 4 Or _
            .transitionTableCount >= .transitionTableCapacity * 3 \ 4 Or _
            .stateListsBuffer.Length > DFA_STATE_BUFFER_LIMIT
    End With
    If b1 Then
        ClearCacheKeepingState stateStruct, pp1
        stateId0 = 0 ' the old source ID no longer belongs to this cache
    End If
    StateHashTableInsert stateStruct, context, pp1, stateId1
    ' State zero is used only for the initial closure and after a cache reset.
    ' Initial closures depend on pc and surrounding input; never cache that edge.
    If stateId0 <> 0 And sp <> spLast Then _
        TransitionTableInsert stateStruct, stateId0, currentChar, stateId1 Or action
    stateId0 = stateId1

ApplyAction:
    ' Use the same action replay on cache hits and misses. In extensive mode,
    ' several branches can accept in one transition; CUR is furthest in the scan
    ' direction and takes precedence over PREV.
    If action And ACTION_SET_LAST_MATCH_CUR Then
        lastMatch = sp
    ElseIf action And ACTION_SET_LAST_MATCH_PREV Then
        lastMatch = sp - spDelta
    End If
    If action And finishMask Then GoTo Finished
    GoTo ContinueWithNextChar

Finished:
    outLastMatch = lastMatch
    Exit Sub

InternalError:
    Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR
End Sub

'-------------------------------------------------------
' Sub: ParseFormatString
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   parsedFormat - see vba-regex
'   formatString - see vba-regex
'   bytecode - see vba-regex
'   pattern - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' ---- RegexReplace ----
Private Sub ParseFormatString(ByRef parsedFormat As ArrayBuffer, ByRef formatString As String, ByRef bytecode() As Long, ByRef pattern As String)
    Dim curPos As Long, lastPos As Long, c As Long, formatStringLen As Long, num As Long, substrLen As Long, identifierId As Long

    Const UNICODE_DOLLAR As Long = 36
    Const UNICODE_AMP As Long = 38
    Const UNICODE_SQUOTE As Long = 39
    Const UNICODE_DIGIT_0 As Long = 48
    Const UNICODE_DIGIT_9 As Long = 57
    Const UNICODE_LT As Long = 60
    Const UNICODE_BACKTICK As Long = 96
    Const UNICODE_TILDE As Long = 126

    formatStringLen = Len(formatString)
    curPos = 1
    lastPos = 1
    Do
        curPos = InStr(curPos, formatString, "$", vbBinaryCompare)
        If curPos = 0 Then Exit Do
        If curPos = formatStringLen Then GoTo InvalidReplacementString
        curPos = curPos + 1
        c = AscW(Mid$(formatString, curPos, 1))
        If c = UNICODE_DOLLAR Then
            If curPos - lastPos = 1 Then
                AppendLong parsedFormat, REPL_DOLLAR
            Else
                AppendThree parsedFormat, REPL_SUBSTR, lastPos, curPos - lastPos
            End If
            curPos = curPos + 1
        Else
            substrLen = curPos - lastPos - 1
            If substrLen > 0 Then AppendThree parsedFormat, REPL_SUBSTR, lastPos, substrLen
            Select Case c
            Case UNICODE_AMP
                AppendLong parsedFormat, REPL_ACTUAL
                curPos = curPos + 1
            Case UNICODE_SQUOTE
                AppendLong parsedFormat, REPL_SUFFIX
                curPos = curPos + 1
            Case UNICODE_LT
                If curPos = formatStringLen Then GoTo InvalidReplacementString
                lastPos = curPos + 1
                curPos = InStr(lastPos, formatString, ">", vbBinaryCompare)
                If curPos = 0 Then GoTo InvalidReplacementString ' no closing ">"
                If curPos = lastPos Then GoTo InvalidReplacementString ' empty identifier

                identifierId = GetIdentifierId(bytecode, pattern, Mid$(formatString, lastPos, curPos - lastPos))
                If identifierId >= 0 Then AppendTwo parsedFormat, REPL_NAMED, identifierId

                curPos = curPos + 1
            Case UNICODE_BACKTICK
                AppendLong parsedFormat, REPL_PREFIX
                curPos = curPos + 1
            Case UNICODE_TILDE
                ' ignore
                curPos = curPos + 1
            Case Else
                ' Todo: Check whether we can merge this with parsing a number within a regex
                If c < UNICODE_DIGIT_0 Then GoTo InvalidReplacementString
                If c > UNICODE_DIGIT_9 Then GoTo InvalidReplacementString
                num = 0
                Do
                    If num > LONG_MAX_DIV_10 Then GoTo InvalidReplacementString

                    num = 10 * num
                    c = c - UNICODE_DIGIT_0

                    If num > LONG_MAX - c Then GoTo InvalidReplacementString

                    num = num + c

                    curPos = curPos + 1
                    If curPos > formatStringLen Then Exit Do
                    c = AscW(Mid$(formatString, curPos, 1))
                    If c < UNICODE_DIGIT_0 Then Exit Do
                    If c > UNICODE_DIGIT_9 Then Exit Do
                Loop
                If num = 0 Then GoTo InvalidReplacementString ' captures are numbered from 1
                AppendTwo parsedFormat, REPL_NUMBERED, num
            End Select
        End If
        lastPos = curPos
    Loop

    substrLen = formatStringLen + 1 - lastPos
    If substrLen > 0 Then AppendThree parsedFormat, REPL_SUBSTR, lastPos, substrLen
    AppendLong parsedFormat, REPL_END

    Exit Sub
InvalidReplacementString:
    Err.Raise REGEX_ERR_INVALID_REPLACEMENT_STRING
End Sub

'-------------------------------------------------------
' Sub: AppendFormatted
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   sb - see vba-regex
'   sHaystack - see vba-regex
'   captures - see vba-regex
'   formatString - see vba-regex
'   parsed - see vba-regex
'   parsedStartPos - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Sub AppendFormatted( _
    ByRef sb As StaticStringBuilder, _
    ByRef sHaystack As String, _
    ByRef captures As CapturesTy, _
    ByRef formatString As String, _
    ByRef parsed() As Long, _
    Optional ByVal parsedStartPos As Long = 0 _
)
    Dim j As Long, num As Long

    j = parsedStartPos
    Do
        Select Case parsed(j)
        Case REPL_END
            Exit Do
        Case REPL_DOLLAR
            AppendStr sb, "$"
            j = j + 1
        Case REPL_SUBSTR
            AppendStr sb, Mid$(formatString, parsed(j + 1), parsed(j + 2))
            j = j + 3
        Case REPL_PREFIX
            AppendStr sb, Left$(sHaystack, captures.entireMatch.start - 1)
            j = j + 1
        Case REPL_SUFFIX
            AppendStr sb, Mid$(sHaystack, captures.entireMatch.start + captures.entireMatch.Length)
            j = j + 1
        Case REPL_ACTUAL
            AppendStr sb, Mid$(sHaystack, captures.entireMatch.start, captures.entireMatch.Length)
            j = j + 1
        Case REPL_NUMBERED
            num = parsed(j + 1)
            If num <= captures.nNumberedCaptures Then
                With captures.numberedCaptures(num - 1)
                    If .Length > 0 Then AppendStr sb, Mid$(sHaystack, .start, .Length)
                End With
            End If
            j = j + 2
        Case REPL_NAMED
            num = captures.namedCaptures(parsed(j + 1))
            If num >= 0 Then
                If num <= captures.nNumberedCaptures Then
                    With captures.numberedCaptures(num - 1)
                        If .Length > 0 Then AppendStr sb, Mid$(sHaystack, .start, .Length)
                    End With
                End If
            End If
            j = j + 2
        Case Else
            Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR
        End Select
    Loop

End Sub

'-------------------------------------------------------
' Function: TryInitializeRegex
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   pattern - see vba-regex
'   caseInsensitive - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
' ---- StaticRegex ----
Public Function TryInitializeRegex( _
    ByRef regex As RegexTy, _
    ByRef pattern As String, _
    Optional ByVal caseInsensitive As Boolean = False _
) As Boolean
    ' Only invalid pattern syntax is converted to False; other failures propagate.
    On Error GoTo Fail
    InitializeRegex regex, pattern, caseInsensitive
    TryInitializeRegex = True
    Exit Function

Fail:
    Select Case Err.Number
    Case REGEX_ERR_INVALID_REGEXP_ESCAPE, REGEX_ERR_INVALID_ESCAPE, _
        REGEX_ERR_INVALID_RANGE, REGEX_ERR_UNTERMINATED_CHARCLASS, _
        REGEX_ERR_INVALID_REGEXP_GROUP, REGEX_ERR_INVALID_REGEXP_CHARACTER, _
        REGEX_ERR_INVALID_QUANTIFIER, REGEX_ERR_UNEXPECTED_END_OF_PATTERN, _
        REGEX_ERR_UNEXPECTED_REGEXP_TOKEN, REGEX_ERR_UNEXPECTED_CLOSING_PAREN, _
        REGEX_ERR_INVALID_QUANTIFIER_NO_ATOM, REGEX_ERR_INVALID_IDENTIFIER, _
        REGEX_ERR_INVALID_MODIFIER
        TryInitializeRegex = False
    Case Else
        Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    End Select
End Function

'-------------------------------------------------------
' Sub: InitializeRegex
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   pattern - see vba-regex
'   caseInsensitive - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Sub InitializeRegex( _
    ByRef regex As RegexTy, _
    ByRef pattern As String, _
    Optional ByVal caseInsensitive As Boolean = False _
)
    Dim compiledBytecode() As Long
    ' Compile in isolation, then replace bytecode before changing its metadata.
    Compile compiledBytecode, pattern, caseInsensitive:=caseInsensitive
    regex.bytecode = compiledBytecode
    regex.pattern = pattern
    regex.isCaseInsensitive = caseInsensitive
    regex.stepsLimit = DEFAULT_STEPS_LIMIT
End Sub

'-------------------------------------------------------
' Function: UseDfs
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   multiline - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function UseDfs(ByRef regex As RegexTy, ByVal multiline As Boolean) As Boolean
    Dim anchorOp As Long
    If (regex.bytecode(BYTECODE_IDX_PROPERTIES) And BYTECODE_PROPERTY_REQUIRES_DFS_MATCHING) <> 0 Then
        UseDfs = True
    ElseIf (regex.bytecode(BYTECODE_IDX_PROPERTIES) And BYTECODE_PROPERTY_PREFER_DFS) <> 0 Then
        anchorOp = LeadingStartAnchor(regex.bytecode)
        UseDfs = (anchorOp - (multiline And MODIFIER_M_WRITE) And MODIFIER_M_ACTIVE) = 0
    End If
End Function

'-------------------------------------------------------
' Function: TestRegex
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   str - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
'Test whether a string matches the regex
'@return - `True` if the string matches the regex, `False` otherwise
Public Function TestRegex( _
    ByRef regex As RegexTy, ByRef str As String, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Boolean
    Dim captures As CapturesTy

    If UseDfs(regex, multiline) Then
        TestRegex = DfsMatch( _
            captures, regex.bytecode, str, stepsLimit:=regex.stepsLimit, _
            multiline:=multiline, _
            dotAll:=dotAll _
        ) <> -1
    Else
        TestRegex = DfaMatch( _
            regex.bytecode, str, True, multiline:=multiline, dotAll:=dotAll _
        ) <> -1
    End If
End Function

'-------------------------------------------------------
' Sub: ClearCaptures
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   captures - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
' Invalidate the result without releasing the capture buffers.
Private Sub ClearCaptures(ByRef captures As CapturesTy)
    With captures
        .entireMatch.start = 0
        .entireMatch.Length = 0
        .nNumberedCaptures = 0
        .nNamedCaptures = 0
    End With
End Sub

'-------------------------------------------------------
' Function: ExtractCapturesAt
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   regex - see vba-regex
'   haystack - see vba-regex
'   slp - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Long - see vba-regex
'
' Usage:
'   Private: engine internal
'-------------------------------------------------------
Private Function ExtractCapturesAt( _
    ByRef matcherState As MatcherStateTy, ByRef regex As RegexTy, ByRef haystack As String, _
    ByRef slp As StartLengthPair, ByVal multiline As Boolean, ByVal dotAll As Boolean _
) As Long
    Dim r As Long
    r = NfaMatchFrom( _
        matcherState.captures, regex.bytecode, haystack, slp.start - 1, _
        multiline:=multiline, dotAll:=dotAll, matchAt:=True _
    )
    If r = -1 Or matcherState.captures.entireMatch.start <> slp.start Or _
        matcherState.captures.entireMatch.Length <> slp.Length Then
        ClearCaptures matcherState.captures
        matcherState.current = -1
        Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR, "StaticRegex", "DFA and NFA match spans disagree."
    End If
    ExtractCapturesAt = r
End Function

'-------------------------------------------------------
' Function: MatchRegex
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   regex - see vba-regex
'   haystack - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'   matchFrom - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
' Execute the regex against a string
' A failed match clears the result; capture getters then return empty strings.
Public Function MatchRegex( _
    ByRef matcherState As MatcherStateTy, ByRef regex As RegexTy, ByRef haystack As String, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False, _
    Optional ByVal matchFrom As Long = 1 _
) As Boolean
    Dim expectedInitState As Long, dfaIsPreliminary As Boolean, _
        slp As StartLengthPair
    If UseDfs(regex, multiline) Then
        MatchRegex = DfsMatchFrom( _
            matcherState.context, matcherState.captures, regex.bytecode, haystack, _
            matchFrom - 1, stepsLimit:=regex.stepsLimit, multiline:=multiline, _
            dotAll:=dotAll _
        ) <> -1
    Else
        dfaIsPreliminary = _
            regex.bytecode(BYTECODE_IDX_MAX_PROPER_CAPTURE_SLOT) > 1 Or _
            regex.bytecode(BYTECODE_IDX_N_IDENTIFIERS) > 0
        expectedInitState = DFA_IS_INITIALIZED Or DFA_MULTILINE And multiline Or _
            DFA_DOTALL And dotAll Or DFA_CASE_INSENSITIVE And regex.isCaseInsensitive
        If matcherState.dfaStateStructInitState <> expectedInitState Or _
            matcherState.dfaPattern <> regex.pattern Then
            DfaStateStructureInitialize matcherState.dfaStateStruct, multiline, dotAll
            matcherState.dfaStateStructInitState = expectedInitState
            matcherState.dfaPattern = regex.pattern
        End If
        ' Captures also require the leftmost start. An eager DFA acceptance may
        ' belong to a later start while a higher-priority branch is still running.
        If Not DfaFindMatch( _
            slp, matcherState.dfaStateStruct, regex.bytecode, haystack, matchFrom, _
            False _
        ) Then
            MatchRegex = False
        ElseIf dfaIsPreliminary Then
            ExtractCapturesAt matcherState, regex, haystack, slp, multiline, dotAll
            MatchRegex = True
        Else
            ClearCaptures matcherState.captures
            matcherState.captures.entireMatch = slp
            MatchRegex = True
        End If
    End If
    If Not MatchRegex Then ClearCaptures matcherState.captures
    matcherState.current = -1
End Function

'-------------------------------------------------------
' Sub: InitializeFormat
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   format - see vba-regex
'   regex - see vba-regex
'   text - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Sub InitializeFormat(ByRef format As FormatTy, ByRef regex As RegexTy, ByRef text As String)
    Dim parsed As ArrayBuffer
    ParseFormatString parsed, text, regex.bytecode, regex.pattern
    format.text = text
    format.parsed = parsed.Buffer
End Sub

'-------------------------------------------------------
' Function: FormatMatch
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   haystack - see vba-regex
'   format - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function FormatMatch(ByRef matcherState As MatcherStateTy, ByRef haystack As String, ByRef format As FormatTy) As String
    Dim builder As StaticStringBuilder
    If matcherState.captures.entireMatch.start = 0 Then Exit Function
    AppendFormatted builder, haystack, matcherState.captures, format.text, format.parsed
    FormatMatch = GetStr(builder)
End Function

'-------------------------------------------------------
' Function: GetCapture
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   haystack - see vba-regex
'   num - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function GetCapture(ByRef matcherState As MatcherStateTy, ByRef haystack As String, Optional ByVal num As Long = 0) As String
    If num = 0 Then
        With matcherState.captures.entireMatch
            If .Length > 0 Then GetCapture = Mid$(haystack, .start, .Length) Else GetCapture = vbNullString
        End With
    ElseIf num > 0 And num <= matcherState.captures.nNumberedCaptures Then
        With matcherState.captures.numberedCaptures(num - 1)
            If .Length > 0 Then GetCapture = Mid$(haystack, .start, .Length) Else GetCapture = vbNullString
        End With
    Else
        GetCapture = vbNullString
    End If
End Function

'-------------------------------------------------------
' Function: GetCaptureByName
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   regex - see vba-regex
'   haystack - see vba-regex
'   name - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function GetCaptureByName( _
    ByRef matcherState As MatcherStateTy, _
    ByRef regex As RegexTy, _
    ByRef haystack As String, _
    ByRef name As String _
) As String
    Dim identifierId As Long, captureNum As Long

    identifierId = GetIdentifierId(regex.bytecode, regex.pattern, name)
    If identifierId < 0 Or identifierId >= matcherState.captures.nNamedCaptures Then Exit Function
    captureNum = matcherState.captures.namedCaptures(identifierId)
    If captureNum >= 0 Then
        GetCaptureByName = GetCapture(matcherState, haystack, captureNum)
    Else
        GetCaptureByName = vbNullString
    End If
End Function

'-------------------------------------------------------
' Function: MatchNext
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   regex - see vba-regex
'   haystack - see vba-regex
'   raiseOnLimit - see vba-regex
'
' Returns:
'   Boolean - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function MatchNext( _
    ByRef matcherState As MatcherStateTy, ByRef regex As RegexTy, ByRef haystack As String, _
    Optional ByVal raiseOnLimit As Boolean = False _
) As Boolean
    Dim expectedInitState As Long, dfaIsPreliminary As Boolean, _
        slp As StartLengthPair, r As Long

    If matcherState.current > Len(haystack) Then GoTo NoMatch
    If matcherState.current < 0 Then GoTo NoMatch

    If UseDfs(regex, matcherState.multiline) Then
        r = DfsMatchFrom( _
            matcherState.context, matcherState.captures, regex.bytecode, haystack, _
            matcherState.current, stepsLimit:=regex.stepsLimit, _
            multiline:=matcherState.multiline, dotAll:=matcherState.dotAll, raiseOnLimit:=raiseOnLimit _
        )
    Else
        dfaIsPreliminary = _
            regex.bytecode(BYTECODE_IDX_MAX_PROPER_CAPTURE_SLOT) > 1 Or _
            regex.bytecode(BYTECODE_IDX_N_IDENTIFIERS) > 0
        expectedInitState = DFA_IS_INITIALIZED Or _
            DFA_MULTILINE And matcherState.multiline Or _
            DFA_DOTALL And matcherState.dotAll Or DFA_CASE_INSENSITIVE And regex.isCaseInsensitive
        If matcherState.dfaStateStructInitState <> expectedInitState Or _
            matcherState.dfaPattern <> regex.pattern Then
            DfaStateStructureInitialize matcherState.dfaStateStruct, _
                matcherState.multiline, matcherState.dotAll
            matcherState.dfaStateStructInitState = expectedInitState
            matcherState.dfaPattern = regex.pattern
        End If
        ' Preserve the leftmost start even when the NFA will collect captures.
        If Not DfaFindMatch( _
            slp, matcherState.dfaStateStruct, regex.bytecode, haystack, _
            matcherState.current + 1, False _
        ) Then
            r = -1
        ElseIf (regex.bytecode(BYTECODE_IDX_PROPERTIES) And BYTECODE_PROPERTY_CAPTURES_BY_DFS) <> 0 Then
            ' Tools_RegexEngine: VBScript's captures for a repeated group that can match
            ' empty come from DFS, run from the leftmost start the DFA found.
            r = DfsMatchFrom( _
                matcherState.context, matcherState.captures, regex.bytecode, haystack, _
                slp.start - 1, stepsLimit:=regex.stepsLimit, _
                multiline:=matcherState.multiline, dotAll:=matcherState.dotAll, raiseOnLimit:=raiseOnLimit _
            )
            If r = -1 Or matcherState.captures.entireMatch.start <> slp.start Then
                ClearCaptures matcherState.captures
                matcherState.current = -1
                Err.Raise REGEX_ERR_INTERNAL_LOGIC_ERR, "StaticRegex", "DFA and DFS match starts disagree."
            End If
        ElseIf dfaIsPreliminary Then
            r = ExtractCapturesAt(matcherState, regex, haystack, slp, matcherState.multiline, matcherState.dotAll)
        Else
            ClearCaptures matcherState.captures
            matcherState.captures.entireMatch = slp
            r = slp.start + slp.Length - 1
        End If
    End If
    If r = -1 Then GoTo NoMatch
    matcherState.current = (r - (matcherState.captures.entireMatch.Length = 0)) Or matcherState.localMatch
    MatchNext = True
    Exit Function

NoMatch:
    ClearCaptures matcherState.captures
    matcherState.current = -1
    MatchNext = False
End Function

'-------------------------------------------------------
' Function: MatchReplace
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   replacer - see vba-regex
'   haystack - see vba-regex
'   localMatch - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function MatchReplace( _
    ByRef regex As RegexTy, _
    ByRef replacer As String, _
    ByRef haystack As String, _
    Optional ByVal localMatch As Boolean = False, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As String
    Dim parsedFormat As ArrayBuffer, matcherState As MatcherStateTy, lastEndPos As Long, resultBuilder As StaticStringBuilder

    ParseFormatString parsedFormat, replacer, regex.bytecode, regex.pattern

    lastEndPos = 1
    matcherState.localMatch = localMatch
    matcherState.multiline = multiline
    matcherState.dotAll = dotAll
    Do While MatchNext(matcherState, regex, haystack)
        AppendStr resultBuilder, Mid$(haystack, lastEndPos, matcherState.captures.entireMatch.start - lastEndPos)
        AppendFormatted resultBuilder, haystack, matcherState.captures, replacer, parsedFormat.Buffer

        lastEndPos = matcherState.captures.entireMatch.start + matcherState.captures.entireMatch.Length
    Loop

    AppendStr resultBuilder, Mid$(haystack, lastEndPos)

    MatchReplace = GetStr(resultBuilder)
End Function

'-------------------------------------------------------
' Function: SplitByRegex
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   haystack - see vba-regex
'   localMatch - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   Collection - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function SplitByRegex( _
    ByRef regex As RegexTy, _
    ByRef haystack As String, _
    Optional ByVal localMatch As Boolean = False, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As Collection
    Dim matcherState As MatcherStateTy, lastEndPos As Long, colStrings As Collection
    Dim i As Long, u As Long, s As String

    Set colStrings = New Collection

    lastEndPos = 1
    matcherState.localMatch = localMatch
    matcherState.multiline = multiline
    matcherState.dotAll = dotAll
    Do While MatchNext(matcherState, regex, haystack)
        With matcherState.captures.entireMatch
            colStrings.Add Mid$(haystack, lastEndPos, .start - lastEndPos)
            lastEndPos = .start + .Length
        End With

        u = matcherState.captures.nNumberedCaptures - 1
        For i = 0 To u
            With matcherState.captures.numberedCaptures(i)
                s = vbNullString
                If .Length > 0 Then s = Mid$(haystack, .start, .Length)
                colStrings.Add s
            End With
        Next
    Loop
    colStrings.Add Mid$(haystack, lastEndPos)

    Set SplitByRegex = colStrings
End Function

'-------------------------------------------------------
' Function: MatchThenJoin
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   regex - see vba-regex
'   haystack - see vba-regex
'   format - see vba-regex
'   delimiter - see vba-regex
'   localMatch - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Returns:
'   String - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Function MatchThenJoin( _
    ByRef regex As RegexTy, _
    ByRef haystack As String, _
    Optional ByRef format As String = "$&", _
    Optional ByRef delimiter As String = vbNullString, _
    Optional ByVal localMatch As Boolean = False, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
) As String
    Dim parsedFormat As ArrayBuffer, resultBuilder As StaticStringBuilder, matcherState As MatcherStateTy

    ParseFormatString parsedFormat, format, regex.bytecode, regex.pattern

    matcherState.localMatch = localMatch
    matcherState.multiline = multiline
    matcherState.dotAll = dotAll
    If MatchNext(matcherState, regex, haystack) Then
        AppendFormatted resultBuilder, haystack, matcherState.captures, format, parsedFormat.Buffer
        Do While MatchNext(matcherState, regex, haystack)
            AppendStr resultBuilder, delimiter
            AppendFormatted resultBuilder, haystack, matcherState.captures, format, parsedFormat.Buffer
        Loop
    End If

    MatchThenJoin = GetStr(resultBuilder)
End Function

'-------------------------------------------------------
' Sub: MatchThenList
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   results - see vba-regex
'   regex - see vba-regex
'   haystack - see vba-regex
'   formatStrings - see vba-regex
'   localMatch - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Sub MatchThenList( _
    ByRef results() As String, _
    ByRef regex As RegexTy, _
    ByRef haystack As String, _
    ByRef formatStrings() As String, _
    Optional ByVal localMatch As Boolean = False, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
)
    Dim cola As Long, colb As Long, j As Long, k As Long, m As Long, mm As Long, nMatches As Long
    Dim parsedFormats As ArrayBuffer
    Dim matcherState As MatcherStateTy
    Dim resultBuilder As StaticStringBuilder

    cola = LBound(formatStrings)
    colb = UBound(formatStrings)

    For j = cola To colb
        k = parsedFormats.Length
        AppendLong parsedFormats, 0
        ParseFormatString parsedFormats, formatStrings(j), regex.bytecode, regex.pattern
        parsedFormats.Buffer(k) = parsedFormats.Length - k
    Next

    nMatches = 0

    matcherState.localMatch = localMatch
    matcherState.multiline = multiline
    matcherState.dotAll = dotAll
    Do While MatchNext(matcherState, regex, haystack)
        k = 0
        For j = cola To colb
            m = resultBuilder.Length
            AppendFormatted resultBuilder, haystack, matcherState.captures, formatStrings(j), parsedFormats.Buffer, k + 1
            ' Store the nonnegative Long offset as two UTF-16 characters, low word first.
            AppendStr resultBuilder, ChrW$(m And &HFFFF&) & ChrW$(m \ &H10000&)
            k = k + parsedFormats.Buffer(k)
        Next

        nMatches = nMatches + 1
    Loop

    If nMatches = 0 Then
        ' Create an initialized, zero-length String array.
        results = Split(vbNullString)
    Else
        ReDim results(0 To nMatches - 1, cola To colb) As String
        m = resultBuilder.Length
        For j = nMatches - 1 To 0 Step -1
            For k = colb To cola Step -1
                mm = (AscW(GetSubstr(resultBuilder, m - 1, 1)) And &HFFFF&) + _
                    (AscW(GetSubstr(resultBuilder, m, 1)) And &HFFFF&) * &H10000&
                results(j, k) = GetSubstr(resultBuilder, mm + 1, m - mm - 2)
                m = mm
            Next
        Next
    End If
End Sub

'-------------------------------------------------------
' Sub: InitializeMatcherState
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'   localMatch - see vba-regex
'   multiline - see vba-regex
'   dotAll - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Sub InitializeMatcherState( _
    ByRef matcherState As MatcherStateTy, _
    Optional ByVal localMatch As Boolean = False, _
    Optional ByVal multiline As Boolean = False, _
    Optional ByVal dotAll As Boolean = False _
)
    matcherState.current = 0
    matcherState.localMatch = localMatch
    matcherState.multiline = multiline
    matcherState.dotAll = dotAll
End Sub

'-------------------------------------------------------
' Sub: ResetMatcherState
' Purpose:  vba-regex engine code, as upstream wrote it (see its source)
'
' Parameters:
'   matcherState - see vba-regex
'
' Usage:
'   The engine's own API: see vba-regex's README
'-------------------------------------------------------
Public Sub ResetMatcherState(ByRef matcherState As MatcherStateTy)
    matcherState.current = 0
End Sub
