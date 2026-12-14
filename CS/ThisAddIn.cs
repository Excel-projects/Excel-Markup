using System;
using System.Linq;
using Markup.Scripts;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Markup
{
    /// <summary> 
    /// Used to handle startup and shutdown of the addin
    /// </summary>
    public partial class ThisAddIn
    {
        /// <summary> 
        /// This method is used to handle events in the ribbon
        /// </summary>
        private Ribbon ribbon;

        /// <summary>
        /// This method is triggered on the startup of the addin
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            this.Application.SheetSelectionChange += e_Application_SheetSelectionChange;
        }

        /// <summary> 
        /// This method is triggered after the sheet selection change event
        /// </summary>
        /// <param name="sh">the name of the sheet </param>
        /// <param name="target">the currently selected range </param>
        /// <remarks></remarks>
        private void e_Application_SheetSelectionChange(object sh, Excel.Range target)
        {
        }

        /// <summary>
        /// This method is triggered on the shutdown of the addin
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            this.Application.SheetSelectionChange -= e_Application_SheetSelectionChange;
            ribbon = null;
        }

        /// <summary>
        /// This method is used to create the ribbon
        /// </summary>
        /// <returns></returns>
        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            var settings = new RibbonSettingsService();
            ribbon = new Ribbon();
            var viewModel = new RibbonViewModel(
                new ExcelRibbonSelectionState(() => this.Application),
                settings,
                new RibbonCommandDispatcher(ribbon.ExecuteCommand),
                ribbon.InvalidateRibbon);
            ribbon.Initialize(viewModel, settings);
            return ribbon;
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }

}
