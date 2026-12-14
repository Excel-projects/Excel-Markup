Option Strict On
Option Explicit On

Imports System.Environment
Imports System.Windows.Forms
Imports System.Runtime.InteropServices
Imports System.Diagnostics
Imports Excel = Microsoft.Office.Interop.Excel

Namespace Scripts

    Public Class ErrorHandler

        Public Shared Sub CreateLogRecord()
            Try
                Dim sf As New System.Diagnostics.StackFrame(1)
                Dim caller As System.Reflection.MethodBase = sf.GetMethod()
                Dim currentProcedure As String = caller.Name.Trim()
                My.Application.Log.WriteEntry(String.Format("{0} called by {1} on {2}", currentProcedure, Environment.UserName, Environment.MachineName), TraceEventType.Information)
            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
            End Try
        End Sub

        Public Shared Sub DisplayMessage(ex As Exception, Optional isSilent As Boolean = False)
            Dim frame As New System.Diagnostics.StackFrame(1)
            Dim caller As System.Reflection.MethodBase = frame.GetMethod()
            Dim currentProcedure As String = caller.Name.Trim()
            My.Application.Log.WriteException(ex, TraceEventType.Error, String.Format("{0} failed on {1} at {2}", currentProcedure, Environment.MachineName, Environment.UserName))

            If Not isSilent Then
                MessageBox.Show(GetUserMessage(ex), "Excel Markup", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If
        End Sub

        Public Shared Function IsExpectedException(ex As Exception) As Boolean
            Return TypeOf ex Is COMException OrElse TypeOf ex Is InvalidOperationException OrElse TypeOf ex Is IO.IOException
        End Function

        Private Shared Function GetUserMessage(ex As Exception) As String
            If TypeOf ex Is COMException Then
                Return "Excel could not complete the operation. Check that the workbook is available and try again."
            End If
            If TypeOf ex Is InvalidOperationException Then
                Return "This operation is not available in the current Excel state."
            End If
            If TypeOf ex Is IO.IOException OrElse TypeOf ex Is UnauthorizedAccessException OrElse TypeOf ex Is Security.SecurityException Then
                Return "A file or setting could not be accessed. Check its location and permissions, then try again."
            End If
            If TypeOf ex Is System.ComponentModel.Win32Exception Then
                Return "Windows could not open the requested file or application."
            End If
            Return "The operation could not be completed. Details were recorded in the diagnostic log."
        End Function

        Public Shared Function IsActiveDocument(Optional showMsg As Boolean = False) As Boolean
            Dim activeWorkbook As Excel.Workbook = Nothing
            Dim activeWorksheet As Excel.Worksheet = Nothing
            Try
                Dim application As Excel.Application = Globals.ThisAddIn.Application
                activeWorkbook = application.ActiveWorkbook
                activeWorksheet = TryCast(application.ActiveSheet, Excel.Worksheet)
                Dim hasWorksheet As Boolean = ExcelSelectionState.HasActiveWorksheet(activeWorkbook IsNot Nothing, activeWorksheet IsNot Nothing)
                If Not hasWorksheet AndAlso showMsg Then
                    MessageBox.Show("Open a workbook and select a worksheet range, then try again.", My.Application.Info.Description, MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                End If
                Return hasWorksheet
            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
                Return False
            Finally
                ComObjectHelper.Release(activeWorksheet)
                ComObjectHelper.Release(activeWorkbook)
            End Try
        End Function

        Public Shared Function IsActiveSelection(Optional showMsg As Boolean = False) As Boolean
            Dim checkRange As Excel.Range = Nothing
            Try
                checkRange = TryCast(Globals.ThisAddIn.Application.Selection, Excel.Range)
                'must cast the selection as range or errors
                If checkRange Is Nothing Then
                    If showMsg = True Then
                        MessageBox.Show("The command could not be completed by using the range specified.  Select a single cell within the range and try the command again. [Range]", My.Application.Info.Description, MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                    End If
                    Return False
                Else
                    Return True
                End If

            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
                Return False
            Finally
                ComObjectHelper.Release(checkRange)
            End Try

        End Function

        Public Shared Function IsValidListObject(Optional showMsg As Boolean = False) As Boolean
            Dim tbl As Excel.ListObject = Nothing
            Try
                tbl = Globals.ThisAddIn.Application.ActiveCell.ListObject
                ' directly after the table is created this is not true
                If (tbl Is Nothing) Then
                    If showMsg = True Then
                        MessageBox.Show("The command could not be completed by using the range specified. Select a cell in a table and try again. [ListObject]", My.Application.Info.Description, MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                    End If
                    Return False
                Else
                    Return True
                End If

            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
                Return False
            Finally
                ComObjectHelper.Release(tbl)
            End Try

        End Function

        Private Shared Function IsInCellEditingMode(Optional showMsg As Boolean = False) As Boolean
            Dim application As Excel.Application = Globals.ThisAddIn.Application
            Dim previousDisplayAlerts As Boolean = application.DisplayAlerts
            Dim changed As Boolean = False
            Try
                application.DisplayAlerts = False
                changed = True
                Return False
            Catch ex As COMException
                If showMsg Then MessageBox.Show("Finish editing the cell, then try again.", "No action taken", MessageBoxButtons.OK, MessageBoxIcon.Information)
                System.Diagnostics.Trace.TraceInformation("Unable to change Excel alerts during the edit-mode probe: {0}", ex)
                Return True
            Catch ex As InvalidOperationException
                If showMsg Then MessageBox.Show("Finish editing the cell, then try again.", "No action taken", MessageBoxButtons.OK, MessageBoxIcon.Information)
                System.Diagnostics.Trace.TraceInformation("Excel is not ready during the edit-mode probe: {0}", ex)
                Return True
            Finally
                If changed Then application.DisplayAlerts = previousDisplayAlerts
            End Try
        End Function

        Public Shared Function IsEnabled(Optional showMsg As Boolean = False) As Boolean
            Try
                Dim hasWorksheet As Boolean = IsActiveDocument(showMsg)
                Dim hasRange As Boolean = hasWorksheet AndAlso IsActiveSelection(showMsg)
                Dim isEditing As Boolean = hasRange AndAlso IsInCellEditingMode(showMsg)
                Return ExcelSelectionState.CanEnableMarkup(hasWorksheet, hasRange, isEditing)
            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
                Return False
            End Try
        End Function

        Public Shared Function IsAvailable(Optional showMsg As Boolean = False) As Boolean
            Try
                If IsEnabled(showMsg) = False Then
                    Return False
                Else
                    If IsValidListObject(showMsg) = False Then
                        Return False
                    Else
                        Return True
                    End If
                End If

            Catch ex As Exception When IsExpectedException(ex)
                DisplayMessage(ex)
                Return False
            End Try
        End Function

        Public Shared Function IsDate(expression As Object) As Boolean
            If expression IsNot Nothing Then
                If TypeOf expression Is DateTime Then
                    Return True
                End If

                If TypeOf expression Is String Then
                    Dim time1 As DateTime
                    Return DateTime.TryParse(DirectCast(expression, String), time1)
                End If

            End If

            Return False

        End Function

    End Class

    Public NotInheritable Class ExcelApplicationStateScope
        Implements IDisposable

        Private ReadOnly application As Excel.Application
        Private ReadOnly displayAlerts As Boolean
        Private ReadOnly screenUpdating As Boolean
        Private ReadOnly enableEvents As Boolean

        Public Sub New()
            application = Globals.ThisAddIn.Application
            displayAlerts = application.DisplayAlerts
            screenUpdating = application.ScreenUpdating
            enableEvents = application.EnableEvents
        End Sub

        Public Sub Dispose() Implements IDisposable.Dispose
            Restore(Sub() application.DisplayAlerts = displayAlerts)
            Restore(Sub() application.ScreenUpdating = screenUpdating)
            Restore(Sub() application.EnableEvents = enableEvents)
        End Sub

        Private Shared Sub Restore(restoreAction As System.Action)
            Try
                restoreAction()
            Catch ex As COMException
                ErrorHandler.DisplayMessage(ex)
            Catch ex As InvalidOperationException
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub
    End Class

    Public NotInheritable Class ComObjectHelper
        Private Sub New()
        End Sub

        Public Shared Sub Release(Of T As Class)(ByRef comObject As T)
            If comObject Is Nothing Then Return
            Try
                If Marshal.IsComObject(comObject) Then Marshal.ReleaseComObject(comObject)
            Finally
                comObject = Nothing
            End Try
        End Sub
    End Class

    Public NotInheritable Class ExcelSelectionState
        Private Sub New()
        End Sub

        Public Shared Function HasActiveWorksheet(hasActiveWorkbook As Boolean, worksheetIsActive As Boolean) As Boolean
            Return hasActiveWorkbook AndAlso worksheetIsActive
        End Function

        Public Shared Function CanEnableMarkup(hasActiveWorksheet As Boolean, hasRangeSelection As Boolean, isEditingCell As Boolean) As Boolean
            Return hasActiveWorksheet AndAlso hasRangeSelection AndAlso Not isEditingCell
        End Function
    End Class

End Namespace
