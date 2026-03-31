VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CodeHighlighter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' ===============================
'   CodeHighlighter CLASS MODULE
' ===============================
' Fully modular syntax highlighter engine for Word VBA.
' This class contains ALL generic helper routines used by the
' language-specific highlighters in mymacro.bas

' -------------------------------
'   PUBLIC METHODS
' -------------------------------

' Highlight a list of exact keywords (non-destructive)
Public Sub HighlightKeywords(ByVal target As Range, _
                             ByVal keywords As Variant, _
                             ByVal colorValue As Long, _
                             Optional ByVal matchCase As Boolean = True)

    Dim r As Range
    Dim i As Long

    For i = LBound(keywords) To UBound(keywords)
        Set r = target.Duplicate
        With r.Find
            .ClearFormatting
            .Text = keywords(i)
            .MatchWildcards = False
            .MatchWholeWord = True
            .MatchCase = matchCase
            .Wrap = wdFindStop
        End With

        Do While r.Find.Execute
            r.Font.Color = colorValue
            r.SetRange r.End, target.End  ' Move forward to continue safely
        Loop
    Next i
End Sub


' Highlight line-based comments: prefix + to end of line
Public Sub HighlightLineComments(ByVal target As Range, _
                                 ByVal prefix As String, _
                                 ByVal colorValue As Long)

    Dim r As Range
    Dim pattern As String

    pattern = prefix & "[!^13]*"    ' prefix + any chars except paragraph mark

    Set r = target.Duplicate
    With r.Find
        .ClearFormatting
        .Text = pattern
        .MatchWildcards = True
        .MatchCase = False
        .Wrap = wdFindStop
    End With

    Do While r.Find.Execute
        r.Font.Color = colorValue
        r.SetRange r.End, target.End
    Loop

End Sub


' Highlight quoted strings inside the same line
Public Sub HighlightQuotedStrings(ByVal target As Range, _
                                  ByVal quoteChar As String, _
                                  ByVal colorValue As Long)

    Dim r As Range
    Dim pattern As String

    ' Any chars except line break OR the quoteChar
    pattern = quoteChar & "[!^13" & quoteChar & "]@" & quoteChar

    Set r = target.Duplicate
    With r.Find
        .ClearFormatting
        .Text = pattern
        .MatchWildcards = True
        .Wrap = wdFindStop
        .MatchCase = False
    End With

    Do While r.Find.Execute
        r.Font.Color = colorValue
        r.SetRange r.End, target.End
    Loop

End Sub


' Highlight wildcards (safe, controlled)
Public Sub HighlightPattern(ByVal target As Range, _
                            ByVal pattern As String, _
                            ByVal colorValue As Long)

    Dim r As Range
    Set r = target.Duplicate

    With r.Find
        .ClearFormatting
        .Text = pattern
        .MatchWildcards = True
        .MatchCase = False
        .MatchWholeWord = False
        .Wrap = wdFindStop
    End With

    Do While r.Find.Execute
        r.Font.Color = colorValue
        r.SetRange r.End, target.End
    Loop

End Sub


' -------------------------------
'   UTILITIES
' -------------------------------

Public Function DQ() As String
    DQ = Chr(34)
End Function

