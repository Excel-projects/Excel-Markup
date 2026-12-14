using System;
using System.Linq;
using System.Windows.Forms;
using System.Reflection;

namespace Markup.TaskPane
{

    public partial class Settings : UserControl
    {
        private readonly Scripts.IRibbonSettingsService settingsService;
        private readonly Action invalidateRibbon;

        public Settings() : this(new Scripts.RibbonSettingsService(), null)
        {
        }

        public Settings(Scripts.IRibbonSettingsService settingsService, Action invalidateRibbon)
        {
            this.settingsService = settingsService ?? throw new ArgumentNullException(nameof(settingsService));
            this.invalidateRibbon = invalidateRibbon;
            InitializeComponent();
            this.pgdSettings.SelectedObject = Properties.Settings.Default;
        }

        public static void SetLabelColumnWidth(PropertyGrid grid, int width)
        {
            if (grid == null)
                return;

            FieldInfo fi = grid.GetType().GetField("gridView", BindingFlags.Instance | BindingFlags.NonPublic);
            if (fi == null)
                return;

            Control view = fi.GetValue(grid) as Control;
            if (view == null)
                return;

            MethodInfo mi = view.GetType().GetMethod("MoveSplitterTo", BindingFlags.Instance | BindingFlags.NonPublic);
            if (mi == null)
                return;
            mi.Invoke(view, new object[] { width });
        }

        private void pgdSettings_PropertyValueChanged(object s, PropertyValueChangedEventArgs e)
        {
            try
            {
                settingsService.SaveChanges();
                if (invalidateRibbon != null)
                {
                    invalidateRibbon();
                }
            }
            catch (Exception ex)
            {
                Scripts.ErrorHandler.DisplayMessage(ex);
            }
        }
        
    }
}
