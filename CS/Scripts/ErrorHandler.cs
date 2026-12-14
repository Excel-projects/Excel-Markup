using System;
using System.Linq;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using log4net;
using log4net.Config;

[assembly: log4net.Config.XmlConfigurator(Watch = true)]

namespace Markup.Scripts
{
    public class ErrorHandler
    {
        private static readonly ILog log = LogManager.GetLogger(typeof(ErrorHandler));

        public static void SetLogPath()
        {
            XmlConfigurator.Configure();
            log4net.Repository.Hierarchy.Hierarchy h = (log4net.Repository.Hierarchy.Hierarchy)LogManager.GetRepository();
            string logFileName = System.IO.Path.Combine(Properties.Settings.Default.App_LogFilePath, AssemblyInfo.Title + ".log");
            foreach (var a in h.Root.Appenders)
            {
                if (a is log4net.Appender.FileAppender)
                {
                    if (a.Name.Equals("FileAppender"))
                    {
                        log4net.Appender.FileAppender fa = (log4net.Appender.FileAppender)a;
                        fa.File = logFileName;
                        fa.ActivateOptions();
                    }
                }
            }
        }

        public static void CreateLogRecord()
        {
            try
            {
                // gather context
                var sf = new System.Diagnostics.StackFrame(1);
                var caller = sf.GetMethod();
                var currentProcedure = caller.Name.Trim();

                // handle log record
                var logMessage = string.Concat(new Dictionary<string, string>
                {
                    ["PROCEDURE"] = currentProcedure,
                    ["USER NAME"] = Environment.UserName,
                    ["MACHINE NAME"] = Environment.MachineName
                }.Select(x => $"[{x.Key}]=|{x.Value}|"));
                log.Info(logMessage);

            }
            catch (Exception ex) when (IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
        }

        public static void DisplayMessage(Exception ex)
        {
            var sf = new System.Diagnostics.StackFrame(1);
            var caller = sf.GetMethod();
            var currentProcedure = caller.Name.Trim();
            var currentFileName = AssemblyInfo.GetCurrentFileName();
            var errorDescription = ex.ToString().Replace("\r\n", " ");

            var logMessage = string.Concat(new Dictionary<string, string>
            {
                ["PROCEDURE"] = currentProcedure,
                ["USER NAME"] = Environment.UserName,
                ["MACHINE NAME"] = Environment.MachineName,
                ["FILE NAME"] = currentFileName,
                ["DESCRIPTION"] = errorDescription,
            }.Select(x => $"[{x.Key}]=|{x.Value}|"));
            log.Error(logMessage);
            MessageBox.Show(GetUserMessage(ex), "Excel Markup", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        public static bool IsExpectedException(Exception ex)
        {
            return ex is COMException || ex is InvalidOperationException || ex is System.IO.IOException;
        }

        private static string GetUserMessage(Exception ex)
        {
            if (ex is COMException)
            {
                return "Excel could not complete the operation. Check that the workbook is available and try again.";
            }

            if (ex is InvalidOperationException)
            {
                return "This operation is not available in the current Excel state.";
            }

            if (ex is System.IO.IOException || ex is UnauthorizedAccessException || ex is System.Security.SecurityException)
            {
                return "A file or setting could not be accessed. Check its location and permissions, then try again.";
            }

            if (ex is System.ComponentModel.Win32Exception)
            {
                return "Windows could not open the requested file or application.";
            }

            return "The operation could not be completed. Details were recorded in the log.";
        }

        public static bool IsActiveDocument(bool showMsg = false)
        {
            Excel.Workbook activeWorkbook = null;
            Excel.Worksheet activeWorksheet = null;
            try
            {
                Excel.Application application = Globals.ThisAddIn.Application;
                activeWorkbook = application.ActiveWorkbook;
                activeWorksheet = application.ActiveSheet as Excel.Worksheet;
                bool hasActiveWorksheet = ExcelSelectionState.HasActiveWorksheet(activeWorkbook != null, activeWorksheet != null);
                if (hasActiveWorksheet == false && showMsg)
                {
                    MessageBox.Show("The command could not be completed. Please open a workbook and select a worksheet range.", AssemblyInfo.Description, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                }

                return hasActiveWorksheet;
            }
            catch (Exception ex) when (IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return false;
            }
            finally
            {
                ComObjectHelper.Release(ref activeWorksheet);
                ComObjectHelper.Release(ref activeWorkbook);
            }
        }

        public static bool IsActiveSelection(bool showMsg = false)
        {
            Excel.Range checkRange = null;
            try
            {
                checkRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                if (checkRange == null)
                {
                    if (showMsg == true)
                    {
                        MessageBox.Show("The command could not be completed by using the range specified.  Select a single cell within the range and try the command again. [Range]", AssemblyInfo.Description, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                    }
                    return false;
                }
                else
                {
                    return true;
                }
            }
            catch (Exception ex) when (IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return false;
            }
            finally
            {
                ComObjectHelper.Release(ref checkRange);
            }
        }

        private static bool IsInCellEditingMode(bool showMsg = false)
        {
            Excel.Application application = Globals.ThisAddIn.Application;
            bool previousDisplayAlerts = application.DisplayAlerts;
            bool displayAlertsChanged = false;
            bool isEditing = false;
            try
            {
                application.DisplayAlerts = false;
                displayAlertsChanged = true;
            }
            catch (COMException ex)
            {
                if (showMsg)
                {
                    MessageBox.Show("Finish editing the cell, then try again.", "No action taken", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                log.Debug("Unable to change Excel alerts while checking edit mode.", ex);
                isEditing = true;
            }
            catch (InvalidOperationException ex)
            {
                if (showMsg)
                {
                    MessageBox.Show("Finish editing the cell, then try again.", "No action taken", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                log.Debug("Excel is not ready to check edit mode.", ex);
                isEditing = true;
            }
            finally
            {
                if (displayAlertsChanged)
                {
                    application.DisplayAlerts = previousDisplayAlerts;
                }
            }

            return isEditing;
        }

        public static bool IsEnabled(bool showMsg = false)
        {
            try
            {
                bool hasActiveWorksheet = IsActiveDocument(showMsg);
                bool hasRangeSelection = hasActiveWorksheet && IsActiveSelection(showMsg);
                bool isEditingCell = hasRangeSelection && IsInCellEditingMode(showMsg);
                return ExcelSelectionState.CanEnableMarkup(hasActiveWorksheet, hasRangeSelection, isEditingCell);
            }
            catch (Exception ex) when (IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return false;
            }
        }

    }

    public sealed class ExcelApplicationStateScope : IDisposable
    {
        private readonly Excel.Application application;
        private readonly bool displayAlerts;
        private readonly bool screenUpdating;
        private readonly bool enableEvents;

        public ExcelApplicationStateScope()
        {
            application = Globals.ThisAddIn.Application;
            displayAlerts = application.DisplayAlerts;
            screenUpdating = application.ScreenUpdating;
            enableEvents = application.EnableEvents;
        }

        public void Dispose()
        {
            Restore(() => application.DisplayAlerts = displayAlerts);
            Restore(() => application.ScreenUpdating = screenUpdating);
            Restore(() => application.EnableEvents = enableEvents);
        }

        private static void Restore(Action restore)
        {
            try
            {
                restore();
            }
            catch (COMException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
            catch (InvalidOperationException ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }
    }

    public static class ComObjectHelper
    {
        public static void Release<T>(ref T comObject) where T : class
        {
            if (comObject == null)
            {
                return;
            }

            try
            {
                if (Marshal.IsComObject(comObject))
                {
                    Marshal.ReleaseComObject(comObject);
                }
            }
            finally
            {
                comObject = null;
            }
        }
    }
}
