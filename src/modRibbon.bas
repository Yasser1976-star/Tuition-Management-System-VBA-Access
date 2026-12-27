Attribute VB_Name = "ModRibbon"
Option Explicit

Public Sub Ribbon_OpenTeachers(control As IRibbonControl)
    frmTeachers.Show
End Sub

Public Sub Ribbon_OpenStudents(control As IRibbonControl)
    frmStudents.Show
End Sub

Public Sub Ribbon_OpenClassrooms(control As IRibbonControl)
    frmClassrooms.Show
End Sub

Public Sub Ribbon_OpenPayments(control As IRibbonControl)
    frmPayments.Show
End Sub

Public Sub Ribbon_OpenEnrollments(control As IRibbonControl)
    frmEnrollments.Show
End Sub

Public Sub Ribbon_OpenAttendance(control As IRibbonControl)
    frmAttendances.Show
End Sub

