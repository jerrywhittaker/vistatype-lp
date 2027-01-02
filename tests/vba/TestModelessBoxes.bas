Attribute VB_Name = "TestModelessBoxes"
'@uses Sh_Box_Remove
'@uses Sh_Box_Push
'@uses Sh_Box_Top
'@uses Sh_Box_AltKeys
'@uses Sh_Box_AltName
'@uses Sh_Box_Press_Means
'@uses Sh_Box_Own_Buttons
'@uses Sh_Box_Way_Out
'@uses Lp_Box_Sel_Is_A_Spot
'
' The list of boxes that stay open, which decides who has F6 and who watches the cursor - Jerry's
' rule, 9/23/2026 (docs/UI-Conventions.md). The newest box up is the one; closing it hands both to
' the box opened before. Strings in and out, because anything reaching Word hangs this runner.
'
' Version: 1.3  Date: 1/2/2027 - what a ribbon press means while a box is up (Sh_Box_Press_Means)
' Version: 1.2  Date: 10/30/2026 - the other five boxes' Alt keys, and Sh_Box_AltName for the
'                                two $pg menus
' Version: 1.1  Date: 10/30/2026 - the Alt keys each box binds in Word while it is the newest
' Version: 1.0  Date: 9/23/2026
'
Option Explicit

Public Function TestModelessBoxes_Suite() As TestSuite
    Dim Suite As New TestSuite
    Dim s As String
    Suite.Description = "Boxes that stay open share F6"

    With Suite.Test("no box up: nobody has F6")
        .IsEqual Sh_Box_Top(""), ""
    End With

    With Suite.Test("the newest box has F6")
        s = Sh_Box_Push("", "tocb")
        .IsEqual Sh_Box_Top(s), "tocb"
        s = Sh_Box_Push(s, "rst")
        .IsEqual Sh_Box_Top(s), "rst"
    End With

    With Suite.Test("closing the newest hands F6 to the one before")
        s = Sh_Box_Push(Sh_Box_Push("", "tocb"), "rst")
        s = Sh_Box_Remove(s, "rst")
        .IsEqual Sh_Box_Top(s), "tocb"
    End With

    With Suite.Test("closing an older box leaves the newest with F6")
        s = Sh_Box_Push(Sh_Box_Push(Sh_Box_Push("", "pg"), "tocb"), "rst")
        s = Sh_Box_Remove(s, "tocb")
        .IsEqual Sh_Box_Top(s), "rst"
        s = Sh_Box_Remove(s, "rst")
        .IsEqual Sh_Box_Top(s), "pg"
    End With

    With Suite.Test("the last box closing leaves nothing, so F6 goes back to Word")
        s = Sh_Box_Remove(Sh_Box_Push("", "pg"), "pg")
        .IsEqual s, ""
        .IsEqual Sh_Box_Top(s), ""
    End With

    With Suite.Test("a box opened again moves to the top, never listed twice")
        s = Sh_Box_Push(Sh_Box_Push(Sh_Box_Push("", "tocb"), "rst"), "tocb")
        .IsEqual Sh_Box_Top(s), "tocb"
        s = Sh_Box_Remove(s, "tocb")
        .IsEqual Sh_Box_Top(s), "rst"
        s = Sh_Box_Remove(s, "rst")
        .IsEqual s, ""
    End With

    With Suite.Test("closing a box that is not up changes nothing")
        s = Sh_Box_Push("", "tocb")
        .IsEqual Sh_Box_Remove(s, "rst"), s
        .IsEqual Sh_Box_Remove("", "rst"), ""
    End With

    ' --- the box's own Alt keys, bound in Word while it is the newest (10/30/2026). Which letters
    ' are on each form is held by tests/test_box_alt_keys_in_book.py; this is the function itself.
    With Suite.Test("357 and 375 bind their own Alt keys")
        .IsEqual Sh_Box_AltKeys("fil"), "1234567890FD"
        .IsEqual Sh_Box_AltKeys("rst"), "AUDEFPLCV"
    End With

    With Suite.Test("the TOC box, 348, the $pg menus and 402 bind their own Alt keys")
        .IsEqual Sh_Box_AltKeys("tocb"), "CAROD"
        .IsEqual Sh_Box_AltKeys("hv"), "ODSALT"
        .IsEqual Sh_Box_AltKeys("pg2"), "LDW"
        .IsEqual Sh_Box_AltKeys("pg4"), "RDW"
        .IsEqual Sh_Box_AltKeys("msg"), "OC"
    End With

    With Suite.Test("no box, or a $pg validation with no menu up, binds no Alt keys")
        .IsEqual Sh_Box_AltKeys(""), ""
        .IsEqual Sh_Box_AltKeys("pg0"), ""
        .IsEqual Sh_Box_AltKeys("pg"), ""
    End With

    With Suite.Test("the $pg menus' keys follow the menu on screen; other boxes keep their name")
        .IsEqual Sh_Box_AltName("pg", 2), "pg2"
        .IsEqual Sh_Box_AltName("pg", 4), "pg4"
        .IsEqual Sh_Box_AltName("pg", 0), "pg0"
        .IsEqual Sh_Box_AltName("tocb", 2), "tocb"
        .IsEqual Sh_Box_AltName("msg", 4), "msg"
        .IsEqual Sh_Box_AltName("", 0), ""
    End With

    ' --- what the out-of-range messages (389, 390) are about
    With Suite.Test("a placed cursor or a selected picture is a spot")
        .IsOk Lp_Box_Sel_Is_A_Spot(wdSelectionIP)
        .IsOk Lp_Box_Sel_Is_A_Spot(wdSelectionInlineShape)
        .IsOk Lp_Box_Sel_Is_A_Spot(wdSelectionShape)
    End With

    With Suite.Test("a stretch of text being selected is not")
        .NotOk Lp_Box_Sel_Is_A_Spot(wdSelectionNormal)
        .NotOk Lp_Box_Sel_Is_A_Spot(wdSelectionColumn)
    End With

    ' --- one box at a time, 1/2/2027
    With Suite.Test("during a $pg validation the template and the cleanups are refused")
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Attach_Lp_Template", True, False), "refuse"
        .IsEqual Sh_Box_Press_Means("pg", "Dx_Attach_BANA_Template", True, False), "refuse"
        .IsEqual Sh_Box_Press_Means("pg", "Lp_File_Fix_Sequence", True, False), "refuse"
        .IsEqual Sh_Box_Press_Means("pg", "Dx_File_Fix_Sequence", False, True), "refuse"
    End With

    With Suite.Test("Manual Tag Ref Page runs in the book, not over the tag list or another document")
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Manual_Tag_with_Dollar_pg", True, False), "run"
        .IsEqual Sh_Box_Press_Means("pg", "Dx_Manual_Tag_with_Dollar_pg", True, False), "run"
        .IsEqual Sh_Box_Press_Means("pg", "LP_MANUAL_TAG_WITH_DOLLAR_PG", True, False), "run"
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Manual_Tag_with_Dollar_pg", False, True), "list"
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Manual_Tag_with_Dollar_pg", False, False), "refuse"
    End With

    With Suite.Test("Manual Tag Ref Page is refused with any other box up")
        .IsEqual Sh_Box_Press_Means("fil", "Lp_Manual_Tag_with_Dollar_pg", True, False), "refuse"
        .IsEqual Sh_Box_Press_Means("msg", "Dx_Manual_Tag_with_Dollar_pg", True, False), "refuse"
    End With

    With Suite.Test("a box's own button brings it forward; another box's is refused")
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Validate_Dollar_PG", False, True), "front"
        .IsEqual Sh_Box_Press_Means("pg", "Dx_Ref_Pg_Number_Sequence_Menu", True, False), "front"
        .IsEqual Sh_Box_Press_Means("fil", "Lp_Type_Fill_In_Line", False, False), "front"
        .IsEqual Sh_Box_Press_Means("rst", "Lp_Picture_Tools_Menu_Starter", False, False), "front"
        .IsEqual Sh_Box_Press_Means("fil", "Lp_Picture_Tools_Menu_Starter", False, False), "refuse"
    End With

    With Suite.Test("the paragraph buttons, and a button nobody has listed, are refused")
        .IsEqual Sh_Box_Press_Means("fil", "Lp_Keep_With_Next_Para", False, False), "refuse"
        .IsEqual Sh_Box_Press_Means("pg", "Lp_Toggle_Space_After_Current_Para", True, False), "refuse"
        .IsEqual Sh_Box_Press_Means("hv", "A_Button_Added_Later", False, False), "refuse"
        .IsEqual Sh_Box_Press_Means("msg", "DN_Menu_Starter", False, False), "refuse"
        .IsEqual Sh_Box_Press_Means("msg", "", False, False), "refuse"
    End With

    With Suite.Test("the message names the button that closes the box")
        .IsEqual Sh_Box_Way_Out("pg"), "'Done - Exit validation'"
        .IsEqual Sh_Box_Way_Out("msg"), "Okay or Cancel"
        .IsEqual Sh_Box_Way_Out("fil"), "Done"
    End With

    Set TestModelessBoxes_Suite = Suite
End Function
