Option Strict On
Option Explicit On

Imports Markup.Scripts

Public Class ThisAddIn

    Private ribbon As Ribbon

    Protected Overrides Function CreateRibbonExtensibilityObject() As Microsoft.Office.Core.IRibbonExtensibility
        Dim settings As New RibbonSettingsService()
        ribbon = New Ribbon()
        Dim viewModel As New RibbonViewModel(
            New ExcelRibbonSelectionState(Me.Application),
            settings,
            New RibbonCommandDispatcher(AddressOf ribbon.ExecuteCommand),
            AddressOf ribbon.InvalidateRibbon)
        ribbon.Initialize(viewModel, settings)
        Return ribbon
    End Function

    Private Sub ThisAddIn_Startup() Handles Me.Startup

    End Sub

    Private Sub ThisAddIn_Shutdown() Handles Me.Shutdown

    End Sub

End Class
