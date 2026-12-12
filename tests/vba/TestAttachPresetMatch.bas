Attribute VB_Name = "TestAttachPresetMatch"
'@uses Lp_Attach_Preset_Name
'
' Re-attaching the LP template opens LP user form 338 on the book's own settings (Jerry,
' 12/12/2026). The output media button is worked out from section 1's page by
' Lp_Attach_Preset_Name; these are the nine presets of 338's Click handlers. Nothing here
' touches a document.
'
' Version: 1.0  Date: 12/12/2026
'
Option Explicit

Public Function TestAttachPresetMatch_Suite() As TestSuite
    Dim Suite As New TestSuite
    Suite.Description = "Re-attach: form 338's output media worked out from the page"

    With Suite.Test("each of the nine presets is recognized")
        .IsEqual Lp_Attach_Preset_Name(8.5, 11, 0.5, 0.5, 0.5, 0.5), "MarginHalfInch"
        .IsEqual Lp_Attach_Preset_Name(8.5, 11, 0.75, 0.75, 0.75, 0.75), "MarginTheeFourthsInch"
        .IsEqual Lp_Attach_Preset_Name(8.5, 11, 1, 1, 1, 1), "MarginOneInch"
        .IsEqual Lp_Attach_Preset_Name(7.76, 5.82, 0.2, 0.2, 0.2, 0.2), "Nine_Point_Seven_Tablet"
        .IsEqual Lp_Attach_Preset_Name(8.52, 5.33, 0.2, 0.2, 0.2, 0.2), "Ten_Point_One_Tablet"
        .IsEqual Lp_Attach_Preset_Name(8.18, 6.14, 0.2, 0.2, 0.2, 0.2), "Ten_Point_Two_Tablet"
        .IsEqual Lp_Attach_Preset_Name(8.42, 6.32, 0.2, 0.2, 0.2, 0.2), "Ten_Point_Five_Tablet"
        .IsEqual Lp_Attach_Preset_Name(9.01, 6.3, 0.2, 0.2, 0.2, 0.2), "Eleven_Point_Zero_Tablet"
        .IsEqual Lp_Attach_Preset_Name(7.76, 10.35, 0.2, 0.2, 0.2, 0.2), "Twelve_Point_Nine_Tablet"
    End With

    With Suite.Test("Word's rounding of a page in points still matches")
        ' 7.76 inches is 558.72 points; Word keeps 558.7
        .IsEqual Lp_Attach_Preset_Name(558.7 / 72, 419.05 / 72, 14.4 / 72, 14.4 / 72, 14.4 / 72, 14.4 / 72), _
                 "Nine_Point_Seven_Tablet"
    End With

    With Suite.Test("a custom page or custom margins match nothing")
        .IsEqual Lp_Attach_Preset_Name(8.5, 14, 1, 1, 1, 1), ""
        .IsEqual Lp_Attach_Preset_Name(8.5, 11, 1, 1, 1.25, 1), ""
        .IsEqual Lp_Attach_Preset_Name(8.5, 11, 0.6, 0.6, 0.6, 0.6), ""
    End With

    With Suite.Test("paper turned landscape matches nothing - it goes to Customize")
        .IsEqual Lp_Attach_Preset_Name(11, 8.5, 1, 1, 1, 1), ""
    End With

    With Suite.Test("the 9.7 inch tablet turned portrait matches nothing")
        .IsEqual Lp_Attach_Preset_Name(5.82, 7.76, 0.2, 0.2, 0.2, 0.2), ""
    End With

    Set TestAttachPresetMatch_Suite = Suite
End Function
