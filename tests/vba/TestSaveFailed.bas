Attribute VB_Name = "TestSaveFailed"
'@uses Sh_MB_Words
'@uses Sh_Free_MB
'@uses Sh_Save_Failed_Text
'
' The words of 450 and 451, when a save fails during the DAISY/NIMAS conversion (issue #58).
'
' Version: 1.0  Date: 12/28/2026
'
Option Explicit

Public Function TestSaveFailed_Suite() As TestSuite
    Dim Suite As New TestSuite
    Dim t As String, drv As String
    Suite.Description = "A save that fails during the conversion"

    With Suite.Test("sizes read as MB below 1 GB and GB from there")
        .IsEqual Sh_MB_Words(312), "312 MB"
        .IsEqual Sh_MB_Words(1536), "1.5 GB"
    End With

    With Suite.Test("free space is read for a drive, and is -1 for a web address or nothing")
        .IsOk Sh_Free_MB(Environ$("TEMP"), drv) > 0
        .IsEqual UCase$(drv), UCase$(Left$(Environ$("TEMP"), 2))
        .IsEqual Sh_Free_MB("https://d.docs.live.net/abc/Book", drv), -1
        .IsEqual drv, ""
        .IsEqual Sh_Free_MB("", drv), -1
    End With

    ' The reported case: a 363 MB book, 312 MB free.
    t = Sh_Save_Failed_Text(True, "Math.docx", "C:", 312, 363, "A file error has occurred.", True, False, False)
    With Suite.Test("451: the book is safe, the disk is full, and what to do")
        .IsOk InStr(t, "is safe. It was saved as Math.docx") > 0
        .IsOk InStr(t, "most likely a full disk. Drive C: has 312 MB free, and this book needs about 454 MB") > 0
        .IsOk InStr(t, "press Ctrl+S.") > 0
        .IsOk InStr(t, "A file error has occurred.") > 0
        .IsEqual InStr(t, "Factory Settings"), 0
        .IsEqual InStr(t, "Ctrl+Z"), 0
        .IsEqual InStr(t, "Nothing has been saved"), 0
    End With

    With Suite.Test("with plenty of room Word's own reason is given")
        t = Sh_Save_Failed_Text(True, "Math.docx", "C:", 50000, 363, "The file is locked.", True, False, False)
        .IsEqual InStr(t, "most likely a full disk"), 0
        .IsOk InStr(t, "The file is locked.") > 0
    End With

    With Suite.Test("450: not saved, not lost, and Format Equations only when it is due")
        t = Sh_Save_Failed_Text(False, "Document2", "", -1, 0, "A file error has occurred.", True, False, True)
        .IsOk InStr(t, "has not been saved yet, but it is not lost") > 0
        .IsEqual InStr(t, "most likely a full disk"), 0
        .IsOk InStr(t, "Make room on the drive you are saving to:") > 0
        .IsOk InStr(t, "Factory Settings") > 0
        .IsOk InStr(t, "Format Equations") > 0
        t = Sh_Save_Failed_Text(False, "Document2", "", -1, 0, "A file error has occurred.", False, False, False)
        .IsEqual InStr(t, "Format Equations"), 0
    End With

    With Suite.Test("451 does not say the equations were formatted when MathType could not")
        t = Sh_Save_Failed_Text(True, "Math.docx", "C:", 312, 363, "A file error has occurred.", True, True, False)
        .IsOk InStr(t, "MathType could not format the equations") > 0
        .IsEqual InStr(t, "MathType formatted the equations"), 0
        .IsEqual InStr(t, "only the formatting is lost"), 0
    End With

    Set TestSaveFailed_Suite = Suite
End Function
