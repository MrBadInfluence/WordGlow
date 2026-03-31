Attribute VB_Name = "mymacro"
Option Explicit

' ======================================================
'   MAIN SYNTAX HIGHLIGHTER MACRO (ENTRY POINT)
' ======================================================

Sub HighlightSelectedCode()

    Dim selRange As Range
    Dim lang As String
    Dim CH As New CodeHighlighter

    If Selection.Type <> wdSelectionNormal Then
        MsgBox "Select some code first.", vbInformation
        Exit Sub
    End If

    Set selRange = Selection.Range.Duplicate
    selRange.Font.ColorIndex = wdAuto

    frmLanguageSelector.Show
    lang = frmLanguageSelector.cmbLanguages.Value

    If lang = "" Then Exit Sub

    Application.ScreenUpdating = False
    Application.UndoRecord.StartCustomRecord "Syntax Highlight"

    On Error GoTo CleanUp

    Select Case LCase$(lang)
        Case "python":      HighlightPython selRange, CH
        Case "c/c++":       HighlightCpp selRange, CH
        Case "javascript":  HighlightJavaScript selRange, CH
        Case "html":        HighlightHtml selRange, CH
        Case Else
            MsgBox "Unsupported language.", vbInformation
    End Select

CleanUp:
    Application.UndoRecord.EndCustomRecord
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "An error occurred during highlighting:" & vbCrLf & _
               Err.Description, vbExclamation
    End If

End Sub


' ======================================================
'   LANGUAGE MODULES (clean, modular, fully improved)
' ======================================================

' --------------------------
'       PYTHON
' --------------------------
Sub HighlightPython(ByVal target As Range, ByVal CH As CodeHighlighter)

    Const C_KEY As Long = vbBlue
    Const C_BUILTIN As Long = RGB(128, 0, 128)
    Const C_STRING As Long = RGB(163, 21, 21)
    Const C_COMMENT As Long = RGB(0, 128, 0)
    Const C_NUM As Long = RGB(43, 145, 175)

    Dim kw As Variant, bi As Variant

    kw = Array("False","True","None","and","as","assert","break","class","continue", _
               "def","del","elif","else","except","finally","for","from","global", _
               "if","import","in","is","lambda","nonlocal","not","or","pass","raise", _
               "return","try","while","with","yield")

    bi = Array("print","len","range","open","int","float","str","list", _
               "dict","set","tuple","sum","min","max")

    CH.HighlightKeywords target, kw, C_KEY
    CH.HighlightKeywords target, bi, C_BUILTIN

    CH.HighlightQuotedStrings target, CH.DQ, C_STRING
    CH.HighlightQuotedStrings target, "'", C_STRING

    CH.HighlightLineComments target, "#", C_COMMENT

    CH.HighlightPattern target, "<[0-9]@>", C_NUM

End Sub


' --------------------------
'       C / C++
' --------------------------
Sub HighlightCpp(ByVal target As Range, ByVal CH As CodeHighlighter)

    Const C_KEY As Long = vbBlue
    Const C_TYPE As Long = RGB(43,145,175)
    Const C_STRING As Long = RGB(163,21,21)
    Const C_COMMENT As Long = RGB(0,128,0)
    Const C_PP As Long = RGB(128,0,128)

    Dim kw As Variant, types As Variant

    kw = Array("if","else","for","while","do","switch","case","default","break", _
               "continue","return","goto","class","struct","public","private", _
               "protected","virtual","override","namespace","using","try","catch", _
               "throw","const","static")

    types = Array("int","long","short","float","double","char","void","bool", _
                  "unsigned","signed","size_t")

    CH.HighlightKeywords target, kw, C_KEY
    CH.HighlightKeywords target, types, C_TYPE

    CH.HighlightQuotedStrings target, CH.DQ, C_STRING
    CH.HighlightQuotedStrings target, "'", C_STRING

    CH.HighlightLineComments target, "//", C_COMMENT

    CH.HighlightPattern target, "^13#[!^13]*", C_PP

End Sub


' --------------------------
'       JAVASCRIPT
' --------------------------
Sub HighlightJavaScript(ByVal target As Range, ByVal CH As CodeHighlighter)

    Const C_KEY As Long = vbBlue
    Const C_BUILTIN As Long = RGB(128,0,128)
    Const C_STRING As Long = RGB(163,21,21)
    Const C_COMMENT As Long = RGB(0,128,0)
    Const C_NUM As Long = RGB(43,145,175)

    Dim kw As Variant, bi As Variant

    kw = Array("if","else","for","while","do","switch","case","default","break", _
               "continue","return","try","catch","finally","throw","var","let", _
               "const","function","class","extends","import","export","new","this", _
               "super","in","of","instanceof","typeof","delete","void")

    bi = Array("console","window","document","Array","Object","String","Number", _
               "Boolean","Promise","Math","JSON","Date","Set","Map")

    CH.HighlightKeywords target, kw, C_KEY
    CH.HighlightKeywords target, bi, C_BUILTIN

    CH.HighlightQuotedStrings target, CH.DQ, C_STRING
    CH.HighlightQuotedStrings target, "'", C_STRING
    CH.HighlightQuotedStrings target, "`", C_STRING

    CH.HighlightLineComments target, "//", C_COMMENT
    CH.HighlightPattern target, "/\*[!^13]*\*/", C_COMMENT

    CH.HighlightPattern target, "<[0-9]@>", C_NUM

End Sub


' --------------------------
'          HTML
' --------------------------
Sub HighlightHtml(ByVal target As Range, ByVal CH As CodeHighlighter)

    Const C_TAG As Long = RGB(128,0,128)
    Const C_ATTR As Long = RGB(0,128,0)
    Const C_STRING As Long = RGB(163,21,21)
    Const C_ENT As Long = RGB(43,145,175)

    CH.HighlightPattern target, "<[! >^13]@[!^13]*?>", C_TAG

    CH.HighlightPattern target, " [A-Za-z_:][A-Za-z0-9_\-:.]*=[!^13 ]@", C_ATTR

    CH.HighlightQuotedStrings target, CH.DQ, C_STRING
    CH.HighlightQuotedStrings target, "'", C_STRING

    CH.HighlightPattern target, "&[A-Za-z0-9#]@;", C_ENT

End Sub
