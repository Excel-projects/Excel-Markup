Option Strict Off
Option Explicit On

Imports System.Diagnostics
Imports System.Windows.Forms
Imports Markup.Scripts
'Imports System.IO.Path
'Imports System.Runtime.InteropServices
'Imports Microsoft.Office.Tools.Ribbon
'Imports Excel = Microsoft.Office.Interop.Excel
'Imports System.Windows

Namespace Scripts

    <Runtime.InteropServices.ComVisible(True)>
    Public Class Ribbon
        Implements Office.IRibbonExtensibility
        Private ribbon As Office.IRibbonUI
        Private viewModel As RibbonViewModel
        Private settingsService As IRibbonSettingsService
        Private settingsControl As Global.Markup.Settings
        Private settingsTaskPane As Microsoft.Office.Tools.CustomTaskPane
        Private lineNumber As Integer

#Region "  Ribbon Events  "

        Public Sub New()
        End Sub

        Public Function GetCustomUI(ByVal ribbonID As String) As String Implements Office.IRibbonExtensibility.GetCustomUI
            Return GetResourceText("Markup.Ribbon.xml")
        End Function

        Private Shared Function GetResourceText(ByVal resourceName As String) As String
            Dim asm As Reflection.Assembly = Reflection.Assembly.GetExecutingAssembly()
            Dim resourceNames() As String = asm.GetManifestResourceNames()
            For i As Integer = 0 To resourceNames.Length - 1
                If String.Compare(resourceName, resourceNames(i), StringComparison.OrdinalIgnoreCase) = 0 Then
                    Using resourceReader As IO.StreamReader = New IO.StreamReader(asm.GetManifestResourceStream(resourceNames(i)))
                        If resourceReader IsNot Nothing Then
                            Return resourceReader.ReadToEnd()
                        End If
                    End Using
                End If
            Next
            Return Nothing
        End Function

        Friend Sub Initialize(ribbonViewModel As RibbonViewModel, ribbonSettingsService As IRibbonSettingsService)
            If ribbonViewModel Is Nothing Then Throw New ArgumentNullException(NameOf(ribbonViewModel))
            If ribbonSettingsService Is Nothing Then Throw New ArgumentNullException(NameOf(ribbonSettingsService))
            viewModel = ribbonViewModel
            settingsService = ribbonSettingsService
        End Sub

        Public Sub Ribbon_Load(ByVal ribbonUI As Office.IRibbonUI)
            Me.ribbon = ribbonUI
        End Sub

        Public Function GetButtonImage(ByVal control As Office.IRibbonControl) As System.Drawing.Bitmap
            Try
                Select Case control.Id.ToString
                    Case "grpRevision", "btnRev" : Return My.Resources.Resources.RevTri
                    Case "grpMarkups", "btnCloudAll" : Return My.Resources.Resources.Cloud
                    Case "btnCloudHold" : Return My.Resources.Resources.CloudHold
                    Case "btnCloudHatch" : Return My.Resources.Resources.CloudHatch
                    Case "btnAreaHatch" : Return My.Resources.Resources.Hatch
                    Case "btnCloudPartLeft" : Return My.Resources.Resources.CloudPartLeft
                    Case "btnCloudPartRight" : Return My.Resources.Resources.CloudPartRight
                    Case "btnCloudPartTop" : Return My.Resources.Resources.CloudPartTop
                    Case "btnCloudPartBottom" : Return My.Resources.Resources.CloudPartBottom
                    Case Else : Return Nothing
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                Return Nothing

            End Try

        End Function

        Public Function GetEnabled(ByVal control As Office.IRibbonControl) As Boolean
            Try

                Select Case control.Id
                    Case "btnRev", "btnCloudAll", "btnCloudHold", "btnCloudHatch", "btnAreaHatch", "btnCloudPartLeft", "btnCloudPartRight", "btnCloudPartTop", "btnCloudPartBottom"
                        Return viewModel IsNot Nothing AndAlso viewModel.IsEnabled(control.Id)
                    Case Else
                        Return False
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                Return False
            End Try
        End Function

        Public Function GetLabelText(ByVal control As Office.IRibbonControl) As String
            Try
                Select Case control.Id
                    Case "tabMarkup"
                        If Application.ProductVersion.Substring(0, 2) = "15" Then
                            Return My.Application.Info.Title.ToUpper()
                        Else
                            Return My.Application.Info.Title
                        End If

                    Case "txtCopyright"
                        Return "© " + My.Application.Info.Copyright.ToString
                    Case "txtDescription"
                        Dim AppVersion As String = My.Application.Info.Version.Major & "." & My.Application.Info.Version.Minor & "." & My.Application.Info.Version.Build & "." & My.Application.Info.Version.Revision
                        Return My.Application.Info.Title.Replace("&", "&&") + " " + AppVersion
                    Case "txtReleaseDate"
                        Dim dteCreateDate As DateTime = If(viewModel Is Nothing, My.Settings.App_ReleaseDate, viewModel.ReleaseDate)
                        Return dteCreateDate.ToString("dd-MMM-yyyy")
                    Case "txtRevisionCharacter"
                        Return If(viewModel Is Nothing, My.Settings.Markup_TriangleRevisionCharacter, viewModel.RevisionCharacter)
                    Case Else
                        Return String.Empty
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                Return String.Empty

            End Try

        End Function

        Public Function GetItemCount(ByVal Control As Office.IRibbonControl) As Integer
            Try
                Select Case Control.Id.ToString
                    Case "drpColorType"
                        Return 4
                    Case Else
                        Return 0
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                Return 0

            End Try

        End Function

        Public Function GetItemLabel(ByVal Control As Office.IRibbonControl, Index As Integer) As String
            Try
                Select Case Control.Id.ToString
                    Case "drpColorType"
                        Select Case Index
                            Case 0
                                Return "BLACK"
                            Case 1
                                Return "BLUE"
                            Case 2
                                Return "RED"
                            Case 3
                                Return "GREEN"
                            Case Else
                                Return String.Empty
                        End Select
                    Case Else
                        Return String.Empty
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                Return String.Empty

            End Try

        End Function

        Public Sub OnAction_Dropdown(ByVal control As Office.IRibbonControl, itemId As String, index As Integer)
            MyAction(control, itemId, index)
        End Sub

        Public Sub MyAction(ByVal Control As Office.IRibbonControl, ItemId As String, Index As Integer)
            Try
                Using New ExcelApplicationStateScope()
                    If Control.Id = "drpColorType" AndAlso viewModel IsNot Nothing Then viewModel.SetColorByIndex(Index)
                End Using
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Public Sub GetSelectedItemID(ByVal Control As Office.IRibbonControl, ByRef itemID As Object)
            Try
                Select Case Control.Id.ToString
                    Case "drpColorType"
                        'itemID = My.Settings.ShapeLineColor
                    Case Else
                        itemID = String.Empty
                End Select

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)
                itemID = String.Empty

            End Try

        End Sub

        Public Sub OnAction(ByVal control As Office.IRibbonControl)
            Try
                Using New ExcelApplicationStateScope()
                    If viewModel IsNot Nothing Then viewModel.Execute(control.Id)
                End Using
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Friend Sub ExecuteCommand(controlId As String)
            lineNumber = 0
            Select Case controlId
                Case "btnSelectColor" : SelectLineColor()
                Case "btnUpdateColor" : UpdateLineColor()
                Case "btnRev" : CreateRevisionTriangle()
                Case "btnCloudAll" : CreateCloudPart("ALL")
                Case "btnCloudHold" : CreateCloudHold()
                Case "btnCloudHatch" : CreateCloudHatch()
                Case "btnAreaHatch" : CreateAreaHatching()
                Case "btnCloudPartLeft" : CreateCloudPart("L")
                Case "btnCloudPartRight" : CreateCloudPart("R")
                Case "btnCloudPartTop" : CreateCloudPart("T")
                Case "btnCloudPartBottom" : CreateCloudPart("B")
                Case "btnRemoveLastShape" : RemoveLastShape()
                Case "btnRemoveAllShapes" : RemoveAllShapes()
                Case "btnSettings" : OpenSettings()
                Case "btnOpenReadMe" : OpenReadMe()
                Case "btnOpenNewIssue" : OpenNewIssue()
            End Select
        End Sub

        Public Sub OnChange(ByVal control As Office.IRibbonControl, ByRef text As String)
            Try
                Using New ExcelApplicationStateScope()
                    If control.Id = "txtRevisionCharacter" AndAlso viewModel IsNot Nothing Then viewModel.SetRevisionCharacter(text)
                End Using
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

#End Region

#Region "  Ribbon Buttons  "

        Public Sub CreateRevisionTriangle()
            Try
                If ErrorHandler.IsEnabled() Then
                    Dim selectedRange As Excel.Range = Nothing
                    Dim selectedFont As Excel.Font = Nothing
                    Dim triangleShape As Excel.Shape = Nothing
                    Try
                        selectedRange = TryCast(Globals.ThisAddIn.Application.Selection, Excel.Range)
                        selectedFont = selectedRange.Font
                        Dim y As Double = selectedRange.Top
                        Dim h As Double = selectedRange.RowHeight
                        Dim f As Double = selectedFont.Size
                        Dim geometry As TriangleGeometry = ShapeGeometry.CreateTriangle(selectedRange.Left, y, selectedRange.Width, h, selectedRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter)
                        Dim x As Double = geometry.Left
                        Dim w As Double = geometry.Width
                        Dim triArray(,) As Single = geometry.Points
                        Dim ShapeFirstCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                        triangleShape = Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddPolyline(triArray)
                        triangleShape.Name = "RevTri " & DateTime.Now.ToString(My.Settings.Markup_ShapeDateFormat) & "1"
                        triangleShape.Line.Weight = 1.5
                        Dim tri As String = triangleShape.Name
                        Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddTextbox(Microsoft.Office.Core.MsoTextOrientation.msoTextOrientationHorizontal, CSng(x), CSng(y + h * 0.2), CSng(w), CSng(h * 0.8)).Select()
                        Globals.ThisAddIn.Application.Selection.Characters.Text = My.Settings.Markup_TriangleRevisionCharacter
                        Globals.ThisAddIn.Application.Selection.Font.Color = System.Drawing.ColorTranslator.ToOle(My.Settings.Markup_ShapeLineColor)
                        Globals.ThisAddIn.Application.Selection.Font.Size = f
                        Globals.ThisAddIn.Application.Selection.Border.LineStyle = Excel.Constants.xlNone
                        Globals.ThisAddIn.Application.Selection.Interior.ColorIndex = Excel.Constants.xlNone
                        Globals.ThisAddIn.Application.Selection.Shadow = False
                        Globals.ThisAddIn.Application.Selection.RoundedCorners = False
                        Globals.ThisAddIn.Application.Selection.HorizontalAlignment = Excel.Constants.xlCenter
                        Globals.ThisAddIn.Application.Selection.VerticalAlignment = Excel.Constants.xlCenter
                        Globals.ThisAddIn.Application.Selection.AutoSize = True
                        Dim ShapeLastCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                        CreateShapeGroup(ShapeLastCnt, ShapeFirstCnt)
                        Globals.ThisAddIn.Application.ActiveSheet.Shapes(tri).Select()
                        Globals.ThisAddIn.Application.Selection.Interior.Pattern = Excel.XlPattern.xlPatternNone
                        SetLineColor()
                        Globals.ThisAddIn.Application.ActiveCell.Select()
                    Finally
                        ComObjectHelper.Release(triangleShape)
                        ComObjectHelper.Release(selectedFont)
                        ComObjectHelper.Release(selectedRange)
                    End Try
                End If

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

        Public Sub CreateCloudHold()
            Try
                If ErrorHandler.IsEnabled() Then
                    Dim x As Double = Globals.ThisAddIn.Application.Selection.Left
                    Dim y As Double = Globals.ThisAddIn.Application.Selection.Top
                    Dim h As Double = Globals.ThisAddIn.Application.Selection.Height
                    Dim w As Double = Globals.ThisAddIn.Application.Selection.Width
                    Dim off As Double = 7.5
                    x = x - off / 2
                    w = w + off
                    y = y - off / 2
                    h = h + off
                    Dim ShapeFirstCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    CreateCloudLine(x, y + h, x, y)          ' Left
                    CreateCloudLine(x + w, y + h, x, y + h)  ' Bottom
                    CreateCloudLine(x + w, y, x + w, y + h)  ' Right
                    CreateCloudLine(x, y, x + w, y)          ' Top
                    Dim ShapeLastCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    CreateShapeGroup(ShapeLastCnt, ShapeFirstCnt)
                End If

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

        Public Sub CreateCloudHatch()
            Try
                If ErrorHandler.IsEnabled() Then
                    Dim x As Double = Globals.ThisAddIn.Application.Selection.Left
                    Dim y As Double = Globals.ThisAddIn.Application.Selection.Top
                    Dim h As Double = Globals.ThisAddIn.Application.Selection.Height
                    Dim w As Double = Globals.ThisAddIn.Application.Selection.Width
                    Dim ShapeFirstCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    CreateCloudPart("ALL")
                    CreateHatchArea(x, y, h, w)
                    Dim ShapeLastCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    CreateShapeGroup(ShapeLastCnt, ShapeFirstCnt)
                End If

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

        Public Sub CreateAreaHatching()
            Dim selectedRange As Excel.Range = Nothing
            Dim areas As Excel.Areas = Nothing
            Dim singleArea As Excel.Range = Nothing
            Try
                If Not ErrorHandler.IsEnabled(True) Then Return
                selectedRange = TryCast(Globals.ThisAddIn.Application.Selection, Excel.Range)
                areas = selectedRange.Areas
                Dim firstShapeCount As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                For index As Integer = 1 To areas.Count
                    singleArea = areas.Item(index)
                    CreateHatchArea(singleArea.Left, singleArea.Top, singleArea.Height, singleArea.Width)
                    ComObjectHelper.Release(singleArea)
                Next
                CreateShapeGroup(Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count, firstShapeCount)
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(singleArea)
                ComObjectHelper.Release(areas)
                ComObjectHelper.Release(selectedRange)
            End Try
        End Sub

        Public Sub SelectLineColor()
            SelectColor()
        End Sub

        Public Sub RemoveLastShape()
            Dim worksheet As Excel.Worksheet = Nothing
            Dim shapes As Excel.Shapes = Nothing
            Try
                If Not ErrorHandler.IsActiveDocument(True) Then Return
                If MessageBox.Show("Are you sure you would like to delete the last shape that has been created?", "Delete Last Shape?", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
                worksheet = TryCast(Globals.ThisAddIn.Application.ActiveSheet, Excel.Worksheet)
                shapes = worksheet.Shapes
                Dim lastShapeName As String = My.Settings.Markup_LastShapeName
                For index As Integer = 1 To shapes.Count
                    Dim shape As Excel.Shape = Nothing
                    Try
                        shape = shapes.Item(index)
                        If String.Equals(shape.Name, lastShapeName, StringComparison.Ordinal) Then
                            shape.Delete()
                            Exit For
                        End If
                    Finally
                        ComObjectHelper.Release(shape)
                    End Try
                Next
                My.Settings.Markup_LastShapeName = String.Empty
                settingsService.SaveChanges()
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(shapes)
                ComObjectHelper.Release(worksheet)
            End Try
        End Sub

        Public Sub RemoveAllShapes()
            Dim worksheet As Excel.Worksheet = Nothing
            Dim shapes As Excel.Shapes = Nothing
            Try
                If Not ErrorHandler.IsActiveDocument(True) Then Return
                If MessageBox.Show("Are you sure you would like to delete all Markup shapes in the active worksheet?", "Delete All Shapes?", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
                worksheet = TryCast(Globals.ThisAddIn.Application.ActiveSheet, Excel.Worksheet)
                shapes = worksheet.Shapes
                Dim productPrefix As String = My.Application.Info.Title.ToLowerInvariant()
                For index As Integer = shapes.Count To 1 Step -1
                    Dim shape As Excel.Shape = Nothing
                    Try
                        shape = shapes.Item(index)
                        Dim isMarkupShape As Boolean = shape.Type = Microsoft.Office.Core.MsoShapeType.msoGroup OrElse shape.Type = Microsoft.Office.Core.MsoShapeType.msoLine OrElse shape.Type = Microsoft.Office.Core.MsoShapeType.msoFreeform
                        If isMarkupShape AndAlso shape.Name.IndexOf(productPrefix, StringComparison.OrdinalIgnoreCase) >= 0 Then shape.Delete()
                    Finally
                        ComObjectHelper.Release(shape)
                    End Try
                Next
                My.Settings.Markup_LastShapeName = String.Empty
                settingsService.SaveChanges()
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(shapes)
                ComObjectHelper.Release(worksheet)
            End Try
        End Sub

        Public Sub OpenSettings()
            Try
                If settingsTaskPane IsNot Nothing Then
                    settingsTaskPane.Visible = Not settingsTaskPane.Visible
                    Return
                End If

                settingsControl = New Global.Markup.Settings(settingsService, AddressOf InvalidateRibbon)
                settingsTaskPane = Globals.ThisAddIn.CustomTaskPanes.Add(settingsControl, "Settings for " & My.Application.Info.Title)
                settingsTaskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight
                settingsTaskPane.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange
                settingsTaskPane.Width = 675
                settingsTaskPane.Visible = True
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Public Sub CreateEmailMessage()
            Try
                'Dim Msg As String = "mailto:" + My.Settings.HelpEmail
                'Dim Product As String = My.Application.Info.Title.ToString.Replace("&", "&&")
                'Msg += "?subject=" + Product & " " & My.Application.Info.Version.ToString
                'Msg += "&body=Please create a ticket for user " + Environment.UserName + " "
                'Msg += "on machine " + Environment.MachineName + " "
                'Msg += "and assign it to group: " + My.Settings.HelpGroup + "."
                'System.Diagnostics.Process.Start(Msg)

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

        Public Sub OpenReadMe()
            OpenFile(My.Settings.App_PathReadMe)
        End Sub

#End Region

#Region "  Subroutines  "

        Public Sub CreateArc(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal Length As Double)
            Dim cloudArc As Excel.Shape = Nothing
            Dim activeWorksheet As Excel.Worksheet = Nothing
            Dim shapes As Excel.Shapes = Nothing
            Try
                Dim shapeName As String = My.Application.Info.Title.ToLowerInvariant()
                Dim arcArray(,) As Single = ShapeGeometry.CreateCloudArc(x1, y1, x2, y2)
                activeWorksheet = TryCast(Globals.ThisAddIn.Application.ActiveSheet, Excel.Worksheet)
                shapes = activeWorksheet.Shapes
                cloudArc = shapes.AddPolyline(arcArray)
                cloudArc.Select()
                cloudArc.Name = shapeName & " " & DateTime.Now.ToString(My.Settings.Markup_ShapeDateFormat) & lineNumber.ToString()
                lineNumber += 1
                Globals.ThisAddIn.Application.Selection.Interior.Pattern = Excel.Constants.xlNone
                SetLineColor()
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(cloudArc)
                ComObjectHelper.Release(shapes)
                ComObjectHelper.Release(activeWorksheet)
            End Try
        End Sub

        Public Sub CreateCloudLine(ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double)
            Try
                Dim shapeCountBefore As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                Dim length As Double = My.Settings.Markup_ShapeLineSpacing
                For Each segment As ShapeLine In ShapeGeometry.GetCloudLineSegments(x1, y1, x2, y2, length)
                    CreateArc(segment.X1, segment.Y1, segment.X2, segment.Y2, length)
                Next
                CreateShapeGroup(Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count, shapeCountBefore)
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Public Sub CreateCloudPart(ByVal CloudPart As String)
            Try
                If ErrorHandler.IsEnabled() Then
                    Dim x As Double = Globals.ThisAddIn.Application.Selection.Left
                    Dim y As Double = Globals.ThisAddIn.Application.Selection.Top
                    Dim h As Double = Globals.ThisAddIn.Application.Selection.Height
                    Dim w As Double = Globals.ThisAddIn.Application.Selection.Width
                    Dim ShapeFirstCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    If CloudPart = "B" Or CloudPart = "ALL" Then
                        CreateCloudLine(x, y + h, x + w, y + h)
                    End If
                    If CloudPart = "T" Or CloudPart = "ALL" Then
                        CreateCloudLine(x + w, y, x, y)
                    End If
                    If CloudPart = "L" Or CloudPart = "ALL" Then
                        CreateCloudLine(x, y, x, y + h)
                    End If
                    If CloudPart = "R" Or CloudPart = "ALL" Then
                        CreateCloudLine(x + w, y + h, x + w, y)
                    End If
                    Dim ShapeLastCnt As Integer = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Count
                    CreateShapeGroup(ShapeLastCnt, ShapeFirstCnt)
                End If

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

        Public Sub CreateHatchArea(ByVal x As Double, ByVal y As Double, ByVal h As Double, ByVal w As Double)
            Try
                If Not ErrorHandler.IsEnabled(True) Then Return
                Dim shapeName As String = My.Application.Info.Title.ToLowerInvariant()
                Dim spacing As Double = My.Settings.Markup_ShapeLineSpacing
                For Each line As ShapeLine In ShapeGeometry.GetHatchLines(x, y, h, w, spacing)
                    Dim hatchLine As Excel.Shape = Nothing
                    Try
                        hatchLine = Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddLine(CSng(line.X1), CSng(line.Y1), CSng(line.X2), CSng(line.Y2))
                        hatchLine.Name = shapeName & " " & DateTime.Now.ToString(My.Settings.Markup_ShapeDateFormat) & lineNumber.ToString()
                        lineNumber += 1
                        hatchLine.Select()
                        SetLineColor()
                    Finally
                        ComObjectHelper.Release(hatchLine)
                    End Try
                Next
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Public Sub CreateShapeGroup(ByVal ShapeLast As Integer, ByVal ShapeFirst As Integer)
            Dim shapeRange As Excel.ShapeRange = Nothing
            Dim shapes As Excel.Shapes = Nothing
            Try
                If ShapeLast <= ShapeFirst Then Return
                shapes = Globals.ThisAddIn.Application.ActiveSheet.Shapes
                Dim shapeNames As New List(Of Object)()
                For index As Integer = ShapeFirst + 1 To ShapeLast
                    Dim shape As Excel.Shape = Nothing
                    Try
                        shape = shapes.Item(index)
                        shapeNames.Add(shape.Name)
                    Finally
                        ComObjectHelper.Release(shape)
                    End Try
                Next

                If shapeNames.Count > 1 Then
                    shapeRange = shapes.Range(shapeNames.ToArray())
                    shapeRange.Group()
                    shapeRange.Name = My.Application.Info.Title.ToLowerInvariant() & " " & DateTime.Now.ToString(My.Settings.Markup_ShapeDateFormat) & lineNumber.ToString()
                    lineNumber += 1
                    shapeRange.Select()
                    My.Settings.Markup_LastShapeName = shapeRange.Name
                Else
                    Dim shape As Excel.Shape = Nothing
                    Try
                        shape = shapes.Item(ShapeLast)
                        My.Settings.Markup_LastShapeName = shape.Name
                    Finally
                        ComObjectHelper.Release(shape)
                    End Try
                End If
                settingsService.SaveChanges()
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(shapeRange)
                ComObjectHelper.Release(shapes)
            End Try
        End Sub

        Public Sub SetLineColor()
            Dim selectedShapes As Excel.ShapeRange = Nothing
            Dim line As Excel.LineFormat = Nothing
            Dim foregroundColor As Excel.ColorFormat = Nothing
            Try
                selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange
                line = selectedShapes.Line
                foregroundColor = line.ForeColor
                line.Visible = Microsoft.Office.Core.MsoTriState.msoTrue
                foregroundColor.RGB = System.Drawing.ColorTranslator.ToOle(My.Settings.Markup_ShapeLineColor)
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(foregroundColor)
                ComObjectHelper.Release(line)
                ComObjectHelper.Release(selectedShapes)
            End Try
        End Sub

        Public Function SelectColor() As System.Drawing.Color
            Dim selectedShapes As Excel.ShapeRange = Nothing
            Dim line As Excel.LineFormat = Nothing
            Dim foregroundColor As Excel.ColorFormat = Nothing
            Try
                Using colorDlg As New ColorDialog()
                    If colorDlg.ShowDialog() = DialogResult.OK Then
                        viewModel.SetLineColor(colorDlg.Color)
                    End If
                End Using
                If Not ErrorHandler.IsActiveSelection(False) Then
                    selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange
                    line = selectedShapes.Line
                    foregroundColor = line.ForeColor
                    foregroundColor.RGB = System.Drawing.ColorTranslator.ToOle(My.Settings.Markup_ShapeLineColor)
                End If
                Return My.Settings.Markup_ShapeLineColor
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
                Return System.Drawing.Color.Black
            Finally
                ComObjectHelper.Release(foregroundColor)
                ComObjectHelper.Release(line)
                ComObjectHelper.Release(selectedShapes)
            End Try
        End Function

        Public Sub OpenFile(ByVal FilePath As String)
            If String.IsNullOrWhiteSpace(FilePath) Then Return
            Try
                Using process As New Process()
                    process.StartInfo.FileName = FilePath
                    process.Start()
                End Using
            Catch ex As System.ComponentModel.Win32Exception
                ErrorHandler.DisplayMessage(ex)
            Catch ex As IO.IOException
                ErrorHandler.DisplayMessage(ex)
            Catch ex As UnauthorizedAccessException
                ErrorHandler.DisplayMessage(ex)
            Catch ex As InvalidOperationException
                ErrorHandler.DisplayMessage(ex)
            End Try
        End Sub

        Public Sub InvalidateRibbon()
            If ribbon IsNot Nothing Then ribbon.Invalidate()
        End Sub

        Public Sub UpdateLineColor()
            Dim selectedShapes As Excel.ShapeRange = Nothing
            Try
                If ErrorHandler.IsActiveSelection() Then Return
                selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange
                For index As Integer = 1 To selectedShapes.Count
                    Dim shape As Excel.Shape = Nothing
                    Try
                        shape = selectedShapes.Item(index)
                        If shape.Type <> Microsoft.Office.Core.MsoShapeType.msoTextBox Then
                            shape.Select()
                            SetLineColor()
                            If shape.Name.StartsWith("RevTri", StringComparison.OrdinalIgnoreCase) Then
                                Globals.ThisAddIn.Application.Selection.Font.Color = System.Drawing.ColorTranslator.ToOle(My.Settings.Markup_ShapeLineColor)
                            End If
                        End If
                    Finally
                        ComObjectHelper.Release(shape)
                    End Try
                Next
            Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                ErrorHandler.DisplayMessage(ex)
            Finally
                ComObjectHelper.Release(selectedShapes)
            End Try
        End Sub

        Public Sub OpenNewIssue()
            OpenFile(My.Settings.App_PathNewIssue)
        End Sub

        Public Sub DebugPoint(x As Double, y As Double)
            '--------------------------------------------------------------------------------------------------------------------
            ' debugging routine which simply draws a rectangle centred at the specified coordinates.
            '--------------------------------------------------------------------------------------------------------------------
            Try
                Globals.ThisAddIn.Application.ActiveSheet.Rectangles.Add(x - 3, y - 3, 6, 6).Select()
                Globals.ThisAddIn.Application.Selection.Border.LineStyle = Excel.Constants.xlAutomatic
                Globals.ThisAddIn.Application.Selection.Border.Weight = Excel.XlBorderWeight.xlHairline

            Catch ex As Exception
                ErrorHandler.DisplayMessage(ex)

            End Try

        End Sub

#End Region

    End Class

    Public Interface IRibbonSelectionState
        ReadOnly Property CanMarkup As Boolean
    End Interface

    Public Interface IRibbonSettingsService
        ReadOnly Property LineColor As System.Drawing.Color
        ReadOnly Property RevisionCharacter As String
        ReadOnly Property ReleaseDate As DateTime
        Sub SetLineColor(color As System.Drawing.Color)
        Sub SetRevisionCharacter(character As String)
        Sub SaveChanges()
    End Interface

    Public Interface IRibbonCommandService
        Sub Execute(controlId As String)
    End Interface

    Public NotInheritable Class ExcelRibbonSelectionState
        Implements IRibbonSelectionState

        Private ReadOnly application As Excel.Application

        Public Sub New(application As Excel.Application)
            If application Is Nothing Then Throw New ArgumentNullException(NameOf(application))
            Me.application = application
        End Sub

        Public ReadOnly Property CanMarkup As Boolean Implements IRibbonSelectionState.CanMarkup
            Get
                Dim activeWorkbook As Excel.Workbook = Nothing
                Dim activeWorksheet As Excel.Worksheet = Nothing
                Dim selectedRange As Excel.Range = Nothing
                Try
                    activeWorkbook = application.ActiveWorkbook
                    activeWorksheet = TryCast(application.ActiveSheet, Excel.Worksheet)
                    selectedRange = TryCast(application.Selection, Excel.Range)
                    Return activeWorkbook IsNot Nothing AndAlso activeWorksheet IsNot Nothing AndAlso selectedRange IsNot Nothing
                Catch ex As Exception When ErrorHandler.IsExpectedException(ex)
                    ErrorHandler.DisplayMessage(ex, True)
                    Return False
                Finally
                    ComObjectHelper.Release(selectedRange)
                    ComObjectHelper.Release(activeWorksheet)
                    ComObjectHelper.Release(activeWorkbook)
                End Try
            End Get
        End Property
    End Class

    Public NotInheritable Class RibbonSettingsService
        Implements IRibbonSettingsService

        Public ReadOnly Property LineColor As System.Drawing.Color Implements IRibbonSettingsService.LineColor
            Get
                Return My.Settings.Markup_ShapeLineColor
            End Get
        End Property

        Public ReadOnly Property RevisionCharacter As String Implements IRibbonSettingsService.RevisionCharacter
            Get
                Return My.Settings.Markup_TriangleRevisionCharacter
            End Get
        End Property

        Public ReadOnly Property ReleaseDate As DateTime Implements IRibbonSettingsService.ReleaseDate
            Get
                Return My.Settings.App_ReleaseDate
            End Get
        End Property

        Public Sub SetLineColor(color As System.Drawing.Color) Implements IRibbonSettingsService.SetLineColor
            My.Settings.Markup_ShapeLineColor = color
            SaveChanges()
        End Sub

        Public Sub SetRevisionCharacter(character As String) Implements IRibbonSettingsService.SetRevisionCharacter
            If String.IsNullOrEmpty(character) Then Return
            My.Settings.Markup_TriangleRevisionCharacter = character.Substring(0, 1)
            SaveChanges()
        End Sub

        Public Sub SaveChanges() Implements IRibbonSettingsService.SaveChanges
            My.Settings.Save()
        End Sub
    End Class

    Public NotInheritable Class RibbonCommandDispatcher
        Implements IRibbonCommandService

        Private ReadOnly executeCommand As Action(Of String)

        Public Sub New(executeCommand As System.Action(Of String))
            If executeCommand Is Nothing Then Throw New ArgumentNullException(NameOf(executeCommand))
            Me.executeCommand = executeCommand
        End Sub

        Public Sub Execute(controlId As String) Implements IRibbonCommandService.Execute
            executeCommand(controlId)
        End Sub
    End Class

    Public NotInheritable Class RibbonViewModel
        Private ReadOnly selectionState As IRibbonSelectionState
        Private ReadOnly settings As IRibbonSettingsService
        Private ReadOnly commands As IRibbonCommandService
        Private ReadOnly invalidate As System.Action

        Public Sub New(selectionState As IRibbonSelectionState, settings As IRibbonSettingsService, commands As IRibbonCommandService, invalidate As System.Action)
            If selectionState Is Nothing Then Throw New ArgumentNullException(NameOf(selectionState))
            If settings Is Nothing Then Throw New ArgumentNullException(NameOf(settings))
            If commands Is Nothing Then Throw New ArgumentNullException(NameOf(commands))
            If invalidate Is Nothing Then Throw New ArgumentNullException(NameOf(invalidate))
            Me.selectionState = selectionState
            Me.settings = settings
            Me.commands = commands
            Me.invalidate = invalidate
        End Sub

        Public ReadOnly Property RevisionCharacter As String
            Get
                Return settings.RevisionCharacter
            End Get
        End Property

        Public ReadOnly Property ReleaseDate As DateTime
            Get
                Return settings.ReleaseDate
            End Get
        End Property

        Public Function IsEnabled(controlId As String) As Boolean
            Select Case controlId
                Case "btnRev", "btnCloudAll", "btnCloudHold", "btnCloudHatch", "btnAreaHatch", "btnCloudPartLeft", "btnCloudPartRight", "btnCloudPartTop", "btnCloudPartBottom"
                    Return selectionState.CanMarkup
                Case Else
                    Return False
            End Select
        End Function

        Public Sub Execute(controlId As String)
            commands.Execute(controlId)
        End Sub

        Public Sub SetColorByIndex(index As Integer)
            Select Case index
                Case 0 : SetLineColor(System.Drawing.Color.Black)
                Case 1 : SetLineColor(System.Drawing.Color.Blue)
                Case 2 : SetLineColor(System.Drawing.Color.Red)
                Case 3 : SetLineColor(System.Drawing.Color.Green)
            End Select
        End Sub

        Public Sub SetLineColor(color As System.Drawing.Color)
            settings.SetLineColor(color)
            invalidate()
        End Sub

        Public Sub SetRevisionCharacter(character As String)
            settings.SetRevisionCharacter(character)
            invalidate()
        End Sub
    End Class

    Public Structure ShapeLine
        Public Sub New(x1 As Double, y1 As Double, x2 As Double, y2 As Double)
            Me.X1 = x1
            Me.Y1 = y1
            Me.X2 = x2
            Me.Y2 = y2
        End Sub

        Public Property X1 As Double
        Public Property Y1 As Double
        Public Property X2 As Double
        Public Property Y2 As Double
    End Structure

    Public NotInheritable Class TriangleGeometry
        Public Sub New(left As Double, width As Double, points As Single(,))
            Me.Left = left
            Me.Width = width
            Me.Points = points
        End Sub

        Public ReadOnly Property Left As Double
        Public ReadOnly Property Width As Double
        Public ReadOnly Property Points As Single(,)
    End Class

    Public NotInheritable Class ShapeGeometry
        Private Sub New()
        End Sub

        Public Shared Function CreateTriangle(left As Double, top As Double, selectionWidth As Double, height As Double, centerHorizontally As Boolean) As TriangleGeometry
            Dim width As Double = Convert.ToInt32(height * 2.2 / Math.Sqrt(3))
            If centerHorizontally AndAlso selectionWidth > width Then left += (selectionWidth - width) / 2

            Dim points(3, 1) As Single
            points(0, 0) = CSng(left + width / 2)
            points(0, 1) = CSng(top)
            points(1, 0) = CSng(left)
            points(1, 1) = CSng(top + height)
            points(2, 0) = CSng(left + width)
            points(2, 1) = CSng(top + height)
            points(3, 0) = points(0, 0)
            points(3, 1) = points(0, 1)
            Return New TriangleGeometry(left, width, points)
        End Function

        Public Shared Function GetCloudLineSegments(x1 As Double, y1 As Double, x2 As Double, y2 As Double, spacing As Double) As List(Of ShapeLine)
            ValidateSpacing(spacing)
            Dim dx As Double = x2 - x1
            Dim dy As Double = y2 - y1
            Dim distance As Double = Math.Sqrt(dx * dx + dy * dy)
            Dim segmentCount As Integer = Convert.ToInt32(Math.Ceiling(distance / spacing))
            If segmentCount < 2 Then segmentCount = 2
            Dim deltaX As Double = dx / segmentCount
            Dim deltaY As Double = dy / segmentCount
            Dim segments As New List(Of ShapeLine)(segmentCount)
            Dim startX As Double = x1
            Dim startY As Double = y1
            For index As Integer = 0 To segmentCount - 1
                Dim endX As Double = startX + deltaX
                Dim endY As Double = startY + deltaY
                segments.Add(New ShapeLine(startX, startY, endX, endY))
                startX = endX
                startY = endY
            Next
            Return segments
        End Function

        Public Shared Function CreateCloudArc(x1 As Double, y1 As Double, x2 As Double, y2 As Double) As Single(,)
            Const angleDegrees As Integer = 60
            Const segmentCount As Integer = 6
            Dim points(segmentCount, 1) As Single
            Dim theta As Double = angleDegrees * Math.PI / 180
            Dim midpointX As Double = (x1 + x2) / 2
            Dim midpointY As Double = (y1 + y2) / 2
            Dim dx As Double = x2 - x1
            Dim dy As Double = y2 - y1
            Dim distance As Double = Math.Sqrt(dx * dx + dy * dy)
            Dim radius As Double = distance / 2 / Math.Sin(theta / 2)
            Dim centerX As Double = midpointX + dy / (2 * Math.Tan(theta / 2))
            Dim centerY As Double = midpointY - dx / (2 * Math.Tan(theta / 2))
            Dim deltaTheta As Double = theta / segmentCount
            points(0, 0) = CSng(x1)
            points(0, 1) = CSng(y1)
            Dim arcAngle As Double = Math.Atan2(y1 - centerY, x1 - centerX) - deltaTheta
            For index As Integer = 1 To segmentCount - 1
                points(index, 0) = CSng(centerX + radius * Math.Cos(arcAngle))
                points(index, 1) = CSng(centerY + radius * Math.Sin(arcAngle))
                arcAngle -= deltaTheta
            Next
            points(segmentCount, 0) = CSng(x2)
            points(segmentCount, 1) = CSng(y2)
            Return points
        End Function

        Public Shared Function GetHatchLines(x As Double, y As Double, height As Double, width As Double, spacing As Double) As List(Of ShapeLine)
            ValidateSpacing(spacing)
            Dim left As Double = x
            Dim right As Double = x + width
            Dim top As Double = y
            Dim bottom As Double = y + height
            Dim offset As Double = (Math.Floor((x + y) / spacing) + 1) * spacing - (x + y)
            Dim xPosition As Double = x + offset
            Dim yPosition As Double = top + offset
            Dim lines As New List(Of ShapeLine)()

            If width >= height Then
                While xPosition < right + height
                    Dim x1, y1, x2, y2 As Double
                    If xPosition - left < bottom - top Then
                        x1 = xPosition : y1 = top : x2 = left : y2 = top + (x1 - left)
                    ElseIf xPosition <= right Then
                        x1 = xPosition : y1 = top : x2 = x1 - height : y2 = bottom
                    Else
                        x2 = xPosition - height : y2 = bottom : x1 = right : y1 = bottom - (right - x2)
                    End If
                    lines.Add(New ShapeLine(x1, y1, x2, y2))
                    xPosition += spacing
                End While
            Else
                While yPosition < bottom + width
                    Dim x1, y1, x2, y2 As Double
                    If yPosition - top < width Then
                        x2 = left : y2 = yPosition : x1 = left + (y2 - top) : y1 = top
                    ElseIf yPosition <= bottom Then
                        x2 = left : y2 = yPosition : x1 = right : y1 = y2 - width
                    Else
                        x1 = right : x2 = left + (yPosition - bottom) : y2 = bottom : y1 = bottom - (right - x2)
                    End If
                    lines.Add(New ShapeLine(x1, y1, x2, y2))
                    yPosition += spacing
                End While
            End If
            Return lines
        End Function

        Private Shared Sub ValidateSpacing(spacing As Double)
            If spacing <= 0 OrElse Double.IsNaN(spacing) OrElse Double.IsInfinity(spacing) Then
                Throw New ArgumentOutOfRangeException(NameOf(spacing), "Spacing must be a positive finite number.")
            End If
        End Sub
    End Class

End Namespace