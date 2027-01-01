VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RequiredFieldsEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class: RequiredFieldsEvents
' Purpose: Manages required field validation and event handling for UserForms
'
' Description:
'   Provides event-driven validation for required form controls including
'   TextBox, ListBox, ComboBox, CheckBox, and OptionButton. Automatically
'   validates fields on change events and enables/disables OK buttons based
'   on overall completion status. Adds visual asterisk markers to associated
'   labels to indicate required fields.
'
' Usage:
'   1. Create a collection to hold RequiredFieldsEvents instances
'   2. For each required field:
'      - Create a new RequiredFieldsEvents instance
'      - Set Parent to the UserForm
'      - Set RequiredFields to the shared collection
'      - AddOkBtn to register OK button(s)
'      - Add with the control name suffix
'      - Add the instance to the RequiredFields collection
'
' Example:
'   Private mRequiredFields As Collection
'   Private mReqName As RequiredFieldsEvents
'
'   Private Sub UserForm_Initialize()
'       Set mRequiredFields = New Collection
'
'       Set mReqName = New RequiredFieldsEvents
'       Set mReqName.Parent = Me
'       Set mReqName.RequiredFields = mRequiredFields
'       mReqName.AddOkBtn btnOK
'       mReqName.Add "ProjectName"
'       mRequiredFields.Add mReqName
'   End Sub
'
' Dependencies:
'   - Global_Constants: ErrorColor, ValidControlColor, COMBO_PLACEHOLDER_PATTERN,
'                       REQUIRED_FIELD_MARKER, REQUIRED_FIELD_FONT_SIZE
'   - Tools_Log: LogError (for error logging)
'
' Version: 2.0 Last Modified: November 2025
'
' Change Log:
'   v2.0 - November 2025
'       * Added comprehensive error handling
'       * Split CheckOk into single-purpose procedures
'       * Split Add into single-purpose procedures
'       * Added module and procedure documentation
'       * Moved magic strings to Global_Constants
'       * Removed dead/commented code
'       * Expanded single-line property syntax
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/RequiredFieldsEvents.txt (VBA-Utilities repo)
'===============================================================================
Option Explicit

'---------------------------------------------------------------
' Private Event Variables
' WithEvents controls for capturing Change events
'---------------------------------------------------------------
Private WithEvents tb As MSForms.TextBox
Attribute tb.VB_VarHelpID = -1
Private WithEvents sb As MSForms.ListBox
Attribute sb.VB_VarHelpID = -1
Private WithEvents cb As MSForms.ComboBox
Attribute cb.VB_VarHelpID = -1
Private WithEvents kb As MSForms.CheckBox
Attribute kb.VB_VarHelpID = -1
Private WithEvents op As MSForms.OptionButton
Attribute op.VB_VarHelpID = -1

'---------------------------------------------------------------
' Public Properties
'---------------------------------------------------------------

' Reference to the bound MSForms control
Public mCtrl As MSForms.Control

' Collection of OK buttons to enable/disable based on validation
Public mOkBtnColl As New Collection

' Collection of All RequiredFieldsEvents instances for cross-validation
Public RequiredFields As Collection

' Reference to the parent UserForm
Public parent As MSForms.UserForm

'===============================================================================
' PUBLIC METHODS
'===============================================================================

'---------------------------------------------------------------
' Sub: AddOkBtn
' Purpose: Registers an OK button to be enabled/disabled by validation
' Parameters:
'   btn - CommandButton to control based on validation state
' Notes:
'   Multiple OK buttons can be registered by calling this method
'   multiple times. All registered buttons will be synchronized.
'---------------------------------------------------------------
Public Sub AddOkBtn(ByVal btn As CommandButton)
    On Error GoTo ErrHandler
    
    If btn Is Nothing Then
        Exit Sub
    End If
    
    mOkBtnColl.Add btn
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.AddOkBtn", Err.Number, Err.Description
End Sub

'---------------------------------------------------------------
' Property: Value
' Purpose: Returns the current value of the bound control
' Returns: Variant - The control's value, or Empty on error
'---------------------------------------------------------------
Public Property Get value() As Variant
    On Error Resume Next
    value = mCtrl.value
End Property

'---------------------------------------------------------------
' Sub: Add
' Purpose: Registers a control as a required field with event handling
' Parameters:
'   CtrlName - Name suffix of the control to register
'              (e.g., "ProjectName" matches "txtProjectName", "cboProjectName")
' Notes:
'   - Automatically adds a red asterisk marker to the associated label
'   - The label must be named "lb" + CtrlName (e.g., "lbProjectName")
'   - Binds appropriate Change event based on control type
'---------------------------------------------------------------
Public Sub Add(ByVal CtrlName As String)
    On Error GoTo ErrHandler
    
    If parent Is Nothing Then
        LogError "RequiredFieldsEvents.Add", vbObjectError + 1001, _
            "Parent form must be set before adding controls"
        Exit Sub
    End If
    
    If Len(CtrlName) = 0 Then
        LogError "RequiredFieldsEvents.Add", vbObjectError + 1002, _
            "Control name cannot be empty"
        Exit Sub
    End If
    
    AddRequiredMark CtrlName
    BindControlEvents CtrlName
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.Add", Err.Number, Err.Description
End Sub

'---------------------------------------------------------------
' Sub: CheckOk
' Purpose: Validates All required fields and updates OK button states
' Notes:
'   Called automatically by control Change events.
'   Can also be called manually to force re-validation.
'---------------------------------------------------------------
Public Sub CheckOk()
    Dim AllFieldsValid As Boolean
    
    On Error GoTo ErrHandler
    
    AllFieldsValid = ValidateAllFields()
    UpdateOkButtons AllFieldsValid
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.CheckOk", Err.Number, Err.Description
End Sub

'===============================================================================
' PRIVATE EVENT HANDLERS
'===============================================================================

'---------------------------------------------------------------
' Event: sb_Change
' Purpose: Handles ListBox Change event
'---------------------------------------------------------------
Private Sub sb_Change()
    CheckOk
End Sub

'---------------------------------------------------------------
' Event: cb_Change
' Purpose: Handles ComboBox Change event
'---------------------------------------------------------------
Private Sub cb_Change()
    CheckOk
End Sub

'---------------------------------------------------------------
' Event: kb_Change
' Purpose: Handles CheckBox Change event
'---------------------------------------------------------------
Private Sub kb_Change()
    CheckOk
End Sub

'---------------------------------------------------------------
' Event: tb_Change
' Purpose: Handles TextBox Change event
'---------------------------------------------------------------
Private Sub tb_Change()
    CheckOk
End Sub

'===============================================================================
' PRIVATE HELPER METHODS - VALIDATION
'===============================================================================

'---------------------------------------------------------------
' Function: ValidateAllFields
' Purpose: Validates All required fields and updates their visual state
' Returns: True if All fields are valid, False otherwise
'---------------------------------------------------------------
Private Function ValidateAllFields() As Boolean
    Dim i As Long
    Dim FieldValid As Boolean
    Dim AllValid As Boolean
    
    On Error GoTo ErrHandler
    
    If RequiredFields Is Nothing Then
        ValidateAllFields = True
        Exit Function
    End If
    
    AllValid = True
    
    For i = 1 To RequiredFields.Count
        FieldValid = ValidateSingleField(RequiredFields(i))
        AllValid = AllValid And FieldValid
    Next i
    
    ValidateAllFields = AllValid
    Exit Function
    
ErrHandler:
    LogError "RequiredFieldsEvents.ValidateAllFields", Err.Number, Err.Description
    ValidateAllFields = False
End Function

'---------------------------------------------------------------
' Function: ValidateSingleField
' Purpose: Validates a single required field and updates its appearance
' Parameters:
'   ReqField - The RequiredFieldsEvents instance to validate
' Returns: True if valid, False otherwise
'---------------------------------------------------------------
Private Function ValidateSingleField(ByVal ReqField As RequiredFieldsEvents) As Boolean
    Dim IsValid As Boolean
    Dim CtrlType As String
    
    On Error GoTo ErrHandler
    
    If ReqField Is Nothing Then
        ValidateSingleField = True
        Exit Function
    End If
    
    CtrlType = TypeName(ReqField)
    
    Select Case CtrlType
        Case "CheckBox", "OptionButton"
            ' CheckBox and OptionButton are always considered valid
            ' (user has made a choice by interacting with them)
            IsValid = True
            
        Case Else
            ' For TextBox, ListBox, ComboBox - check for actual value
            IsValid = IsFieldValueValid(ReqField.value)
            UpdateFieldAppearance ReqField.mCtrl, IsValid
    End Select
    
    ValidateSingleField = IsValid
    Exit Function
    
ErrHandler:
    LogError "RequiredFieldsEvents.ValidateSingleField", Err.Number, Err.Description
    ValidateSingleField = False
End Function

'---------------------------------------------------------------
' Function: IsFieldValueValid
' Purpose: Checks if a field value meets required field criteria
' Parameters:
'   FieldValue - The value to validate
' Returns: True if value is non-empty and not a placeholder
'---------------------------------------------------------------
Private Function IsFieldValueValid(ByVal FieldValue As Variant) As Boolean
    On Error GoTo ErrHandler
    
    ' Check for empty value
    If Len(FieldValue & vbNullString) = 0 Then
        IsFieldValueValid = False
        Exit Function
    End If
    
    ' Check for placeholder pattern (e.g., "-- Choose Project --")
    If FieldValue Like COMBO_PLACEHOLDER_PATTERN Then
        IsFieldValueValid = False
        Exit Function
    End If
    
    IsFieldValueValid = True
    Exit Function
    
ErrHandler:
    LogError "RequiredFieldsEvents.IsFieldValueValid", Err.Number, Err.Description
    IsFieldValueValid = False
End Function

'===============================================================================
' PRIVATE HELPER METHODS - UI UPDATE
'===============================================================================

'---------------------------------------------------------------
' Sub: UpdateFieldAppearance
' Purpose: Updates the visual appearance of a control based on validity
' Parameters:
'   ctrl - The control to update
'   IsValid - True for valid (normal) appearance, False for error
'---------------------------------------------------------------
Private Sub UpdateFieldAppearance(ByVal Ctrl As MSForms.Control, ByVal IsValid As Boolean)
    On Error GoTo ErrHandler
    
    If Ctrl Is Nothing Then
        Exit Sub
    End If
    
    If IsValid Then
        Ctrl.BackColor = ValidControlColor
    Else
        Ctrl.BackColor = ErrorColor
    End If
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.UpdateFieldAppearance", Err.Number, Err.Description
End Sub

'---------------------------------------------------------------
' Sub: UpdateOkButtons
' Purpose: Enables or disables All registered OK buttons
' Parameters:
'   EnableButtons - True to enable, False to disable
'---------------------------------------------------------------
Private Sub UpdateOkButtons(ByVal EnableButtons As Boolean)
    Dim i As Long
    
    On Error GoTo ErrHandler
    
    For i = 1 To mOkBtnColl.Count
        mOkBtnColl(i).Enabled = EnableButtons
    Next i
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.UpdateOkButtons", Err.Number, Err.Description
End Sub

'===============================================================================
' PRIVATE HELPER METHODS - CONTROL BINDING
'===============================================================================

'---------------------------------------------------------------
' Sub: AddRequiredMark
' Purpose: Adds a red asterisk marker next to the field's label
' Parameters:
'   CtrlName - Name suffix used to find the associated label
' Notes:
'   The label must be named "lb" + CtrlName
'   Creates a new label named "req" + CtrlName for the asterisk
'---------------------------------------------------------------
Private Sub AddRequiredMark(ByVal CtrlName As String)
    Dim LabelCtrl As MSForms.Control
    Dim MarkerLabel As MSForms.label
    
    On Error GoTo ErrHandler
    
    ' Find the associated label control
    Set LabelCtrl = parent.Controls("lb" & CtrlName)
    
    ' Create the asterisk marker label
    Set MarkerLabel = LabelCtrl.parent.Controls.Add("Forms.Label.1", "req" & CtrlName, True)
    
    With MarkerLabel
        .Font.Size = REQUIRED_FIELD_FONT_SIZE
        .Caption = REQUIRED_FIELD_MARKER
        .ForeColor = vbRed
        .AutoSize = True
        .Top = LabelCtrl.Top
        .Left = LabelCtrl.Left
    End With
    
    ' Shift the original label to make room for the marker
    LabelCtrl.Left = LabelCtrl.Left + MarkerLabel.Width
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.AddRequiredMark", Err.Number, Err.Description
End Sub

'---------------------------------------------------------------
' Sub: BindControlEvents
' Purpose: Finds and binds the appropriate control for event handling
' Parameters:
'   CtrlName - Name suffix to match against control names
' Notes:
'   Searches All controls for names ending with CtrlName
'   Binds to the appropriate WithEvents variable based on type
'---------------------------------------------------------------
Private Sub BindControlEvents(ByVal CtrlName As String)
    Dim Ctrl As MSForms.Control
    Dim CtrlType As String
    
    On Error GoTo ErrHandler
    
    For Each Ctrl In parent.Controls
        If Ctrl.Name Like "*" & CtrlName Then
            CtrlType = TypeName(Ctrl)
            
            Select Case CtrlType
                Case "ListBox"
                    Set mCtrl = Ctrl
                    Set sb = Ctrl
                    
                Case "ComboBox"
                    Set mCtrl = Ctrl
                    Set cb = Ctrl
                    
                Case "CheckBox"
                    Set mCtrl = Ctrl
                    Set kb = Ctrl
                    
                Case "TextBox"
                    Set mCtrl = Ctrl
                    Set tb = Ctrl
                    
                Case "OptionButton"
                    Set mCtrl = Ctrl
                    Set op = Ctrl
            End Select
            
            Exit For
        End If
    Next Ctrl
    
    Exit Sub
    
ErrHandler:
    LogError "RequiredFieldsEvents.BindControlEvents", Err.Number, Err.Description
End Sub
