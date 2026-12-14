using System;
using System.Collections.Generic;
using System.Windows.Forms;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace Markup.Scripts
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
		private Office.IRibbonUI ribbon;
		private RibbonViewModel viewModel;
		private IRibbonSettingsService settingsService;
		private int lineNumber;
		#region | Task Panes |

		public TaskPane.Settings mySettings;
        public Microsoft.Office.Tools.CustomTaskPane myTaskPaneSettings;

		#endregion

        #region | Ribbon Events |

		public Ribbon()
        {
        }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("Markup.Ribbon.xml");
        }

		private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }

        internal void Initialize(RibbonViewModel ribbonViewModel, IRibbonSettingsService ribbonSettingsService)
        {
            viewModel = ribbonViewModel ?? throw new ArgumentNullException(nameof(ribbonViewModel));
            settingsService = ribbonSettingsService ?? throw new ArgumentNullException(nameof(ribbonSettingsService));
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            try
            {
                this.ribbon = ribbonUI;
                Properties.Settings.Default.Markup_LastShapeName = "";
                ErrorHandler.SetLogPath();
                ErrorHandler.CreateLogRecord();
                AssemblyInfo.SetAddRemoveProgramsIcon("ExcelAddin.ico");
                System.Globalization.CultureInfo enUS = new System.Globalization.CultureInfo("en-US");
                System.Threading.Thread.CurrentThread.CurrentCulture = enUS;
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public System.Drawing.Bitmap GetButtonImage(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "grpRevision":
					case "btnRev":
                        return Properties.Resources.RevTri;
					case "grpMarkups":
					case "btnCloudAll":
                        return Properties.Resources.Cloud;
                    case "btnCloudHold":
                        return Properties.Resources.CloudHold;
                    case "btnCloudHatch":
                        return Properties.Resources.CloudHatch;
                    case "btnAreaHatch":
                        return Properties.Resources.Hatch;
                    case  "btnCloudPartLeft":
                        return Properties.Resources.CloudPartLeft;
                    case  "btnCloudPartRight":
                        return Properties.Resources.CloudPartRight;
                    case "btnCloudPartTop":
                        return Properties.Resources.CloudPartTop;
                    case "btnCloudPartBottom":
                        return Properties.Resources.CloudPartBottom;
                    default:
                        return null;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return null;

            }

        }

        public string GetLabelText(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "tabMarkup":
                        if (Application.ProductVersion.Substring(0, 2) == "15") //for Excel 2013
                        {
                            return AssemblyInfo.Title.ToUpper();
                        }
                        else
                        {
                            return AssemblyInfo.Title;
                        }
                    case "txtCopyright":
                        return "© " + AssemblyInfo.Copyright;
                    case "txtDescription":
                        return AssemblyInfo.Title.Replace("&", "&&") + " " + AssemblyInfo.AssemblyVersion;
					case "txtReleaseDate":
						DateTime dteCreateDate = viewModel == null ? Properties.Settings.Default.App_ReleaseDate : viewModel.ReleaseDate;
						return dteCreateDate.ToString("dd-MMM-yyyy");
					case "txtRevisionCharacter":
						return viewModel == null ? Properties.Settings.Default.Markup_TriangleRevisionCharacter : viewModel.RevisionCharacter;
					default:
                        return string.Empty;
                }
            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;
            }
        }

        public int GetItemCount(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "drpColorType":
                        return 4;
                    default:
                        return 0;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return 0;

            }

        }

        public string GetItemLabel(Office.IRibbonControl control, int index)
        {
            try
            {
                switch (control.Id)
                {
                    case "drpColorType":
                        switch (index)
                        {
                            case 0:
                                return "BLACK";
                            case 1:
                                return "BLUE";
                            case 2:
                                return "RED";
                            case 3:
                                return "GREEN";
                            default:
                                return string.Empty;
                        }
                    default:
                        return string.Empty;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return string.Empty;

            }

        }

        public string GetSelectedItemID(Office.IRibbonControl control)
        {
            try
            {
                return control.Id; 

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return control.Id;

            }

        }

        public bool GetEnabled(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "btnRev":
                    case "btnCloudAll":
                    case "btnCloudHold":
                    case "btnCloudHatch":
                    case "btnAreaHatch":
                    case "btnCloudPartLeft":
                    case "btnCloudPartRight":
                    case "btnCloudPartTop":
                    case "btnCloudPartBottom":
                        return viewModel != null && viewModel.IsEnabled(control.Id);
                    default:
                        return false;
                }

            }
            catch (Exception ex)
            {
                ErrorHandler.DisplayMessage(ex);
                return false;

            }

        }

		public void OnAction(Office.IRibbonControl control)
		{
			try
			{
				using (new ExcelApplicationStateScope())
				{
					if (viewModel != null)
					{
						viewModel.Execute(control.Id);
					}
				}
			}
			catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		internal void ExecuteCommand(string controlId)
		{
			lineNumber = 0;
			switch (controlId)
			{
				case "btnSelectColor": SelectLineColor(); break;
				case "btnUpdateColor": UpdateLineColor(); break;
				case "btnRev": CreateRevisionTriangle(); break;
				case "btnCloudAll": CreateCloudPart("ALL"); break;
				case "btnCloudHold": CreateCloudHold(); break;
				case "btnCloudHatch": CreateCloudHatch(); break;
				case "btnAreaHatch": CreateAreaHatching(); break;
				case "btnCloudPartLeft": CreateCloudPart("L"); break;
				case "btnCloudPartRight": CreateCloudPart("R"); break;
				case "btnCloudPartTop": CreateCloudPart("T"); break;
				case "btnCloudPartBottom": CreateCloudPart("B"); break;
				case "btnRemoveLastShape": RemoveLastShape(); break;
				case "btnRemoveAllShapes": RemoveAllShapes(); break;
				case "btnSettings": OpenSettings(); break;
				case "btnOpenReadMe": OpenReadMe(); break;
				case "btnOpenNewIssue": OpenNewIssue(); break;
			}
		}

		public void OnAction_Dropdown(Office.IRibbonControl control, string itemId, int index)
		{
			try
			{
				using (new ExcelApplicationStateScope())
				{
					if (control.Id == "drpColorType" && viewModel != null)
					{
						viewModel.SetColorByIndex(index);
					}
				}
			}
			catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		public void OnChange(Office.IRibbonControl control, ref string text)
		{
			try
			{
				using (new ExcelApplicationStateScope())
				{
					if (control.Id == "txtRevisionCharacter" && viewModel != null)
					{
						viewModel.SetRevisionCharacter(text);
					}
				}
			}
			catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
			{
				ErrorHandler.DisplayMessage(ex);
			}
		}

		#endregion

		#region | Ribbon Buttons |

		public void CreateRevisionTriangle()
        {
            Excel.Shape shpTriangle = null;
            Excel.Shape txtTriangle = null;
            Excel.ShapeRange shapeRange = null;
            Excel.Range selectedRange = null;
            Excel.Range activeCell = null;
            Excel.Font selectedFont = null;
            object textSelectionObject = null;
            dynamic textSelection = null;
            Excel.Font textFont = null;
            Excel.Border textBorder = null;
            Excel.Interior textInterior = null;
            object triangleSelectionObject = null;
            dynamic triangleSelection = null;
            Excel.Interior triangleInterior = null;
            try
            {
                if (ErrorHandler.IsEnabled(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                string shapeName = AssemblyInfo.Title.ToLower();
                selectedRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                selectedFont = selectedRange.Font;
                double y = selectedRange.Top;
                double h = selectedRange.RowHeight;
                double f = selectedFont.Size;
                double selWidth = selectedRange.Width;
                double selLeft = selectedRange.Left;
                double selHorAli = selectedRange.HorizontalAlignment;
                double xlAliCntr = Convert.ToDouble(Excel.XlHAlign.xlHAlignCenter);
                TriangleGeometry triangle = ShapeGeometry.CreateTriangle(selLeft, y, selWidth, h, selHorAli == xlAliCntr);
                double x = triangle.Left;
                double w = triangle.Width;
                float[,] triArray = triangle.Points;

                shpTriangle = Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddPolyline(triArray);
                shpTriangle.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + "1";
                shpTriangle.Line.Weight = Convert.ToSingle(1.5);

                //add a textbox to the triangle
                txtTriangle = Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddTextbox(Microsoft.Office.Core.MsoTextOrientation.msoTextOrientationHorizontal, Convert.ToSingle(x), Convert.ToSingle(y + h * 0.2), Convert.ToSingle(w), Convert.ToSingle(h * 0.8));
                txtTriangle.Select();
                txtTriangle.TextEffect.Text = Properties.Settings.Default.Markup_TriangleRevisionCharacter;
                textSelectionObject = Globals.ThisAddIn.Application.Selection;
                textSelection = textSelectionObject;
                textFont = textSelection.Font;
                textBorder = textSelection.Border;
                textInterior = textSelection.Interior;
                textFont.Color = Properties.Settings.Default.Markup_ShapeLineColor;
                textFont.Size = f;
                textBorder.LineStyle = Excel.Constants.xlNone;
                textInterior.ColorIndex = Excel.Constants.xlNone;
                textSelection.Shadow = false;
                textSelection.RoundedCorners = false;
                txtTriangle.TextFrame.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
                txtTriangle.TextFrame.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;
                txtTriangle.TextFrame.AutoSize = true;
                txtTriangle.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + "2";

                //group both shapes together
                object[] shapes = { shpTriangle.Name, txtTriangle.Name };
                shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes);
                shapeRange.Group();
                shapeRange.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + "3";
                shpTriangle.Select();
                triangleSelectionObject = Globals.ThisAddIn.Application.Selection;
                triangleSelection = triangleSelectionObject;
                triangleInterior = triangleSelection.Interior;
                triangleInterior.Pattern = Excel.XlPattern.xlPatternNone;
                SetLineColor();
                activeCell = Globals.ThisAddIn.Application.ActiveCell;
                activeCell.Select();
                Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
            finally
            {
                ComObjectHelper.Release(ref triangleInterior);
                ComObjectHelper.Release(ref triangleSelectionObject);
                ComObjectHelper.Release(ref textInterior);
                ComObjectHelper.Release(ref textBorder);
                ComObjectHelper.Release(ref textFont);
                ComObjectHelper.Release(ref textSelectionObject);
                ComObjectHelper.Release(ref activeCell);
                ComObjectHelper.Release(ref selectedFont);
                ComObjectHelper.Release(ref selectedRange);
                ComObjectHelper.Release(ref shapeRange);
                ComObjectHelper.Release(ref txtTriangle);
                ComObjectHelper.Release(ref shpTriangle);
            }
        }

        public void CreateCloudHold()
        {
            Excel.Shape cloudLineTop = null;
            Excel.Shape cloudLineRight = null;
            Excel.Shape cloudLineBottom = null;
            Excel.Shape cloudLineLeft = null;
            Excel.ShapeRange shapeRange = null;
            Excel.Range selectedRange = null;
            try
            {
                if (ErrorHandler.IsEnabled(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                string shapeName = AssemblyInfo.Title.ToLower();
                selectedRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                double x = selectedRange.Left;
                double y = selectedRange.Top;
                double h = selectedRange.Height;
                double w = selectedRange.Width;
                double off = 7.5;
                x = x - off / 2;
                w = w + off;
                y = y - off / 2;
                h = h + off;
                cloudLineTop = CreateCloudLine(x, y, x + w, y);
                cloudLineRight = CreateCloudLine(x + w, y, x + w, y + h);
                cloudLineBottom = CreateCloudLine(x + w, y + h, x, y + h);
                cloudLineLeft = CreateCloudLine(x, y + h, x, y);
                if (cloudLineBottom != null && cloudLineTop != null && cloudLineLeft != null && cloudLineRight != null) // only if there are no errors in returning an Excel shape
                {
                    object[] shapes = { cloudLineBottom.Name, cloudLineTop.Name, cloudLineLeft.Name, cloudLineRight.Name };
                    shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes);
                    shapeRange.Group();
                    shapeRange.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat);
                    Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
                }
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
            finally
            {
                ComObjectHelper.Release(ref cloudLineTop);
                ComObjectHelper.Release(ref cloudLineRight);
                ComObjectHelper.Release(ref cloudLineBottom);
                ComObjectHelper.Release(ref cloudLineLeft);
                ComObjectHelper.Release(ref shapeRange);
                ComObjectHelper.Release(ref selectedRange);
            }
        }

        public void CreateCloudHatch()
        {
            Excel.Shape cloudPart = null;
            Excel.Shape hatchArea = null;
            Excel.ShapeRange shapeRange = null;
            Excel.Range selectedRange = null;
            try
            {
                if (ErrorHandler.IsEnabled(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                string shapeName = AssemblyInfo.Title.ToLower();
                selectedRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                double x = selectedRange.Left;
                double y = selectedRange.Top;
                double h = selectedRange.Height;
                double w = selectedRange.Width;
                cloudPart = CreateCloudPart("ALL");
                hatchArea = CreateHatchArea(x, y, h, w);
                if (cloudPart != null && hatchArea != null) 
                {
                    object[] shapes = { cloudPart.Name, hatchArea.Name };
                    shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes); //.Group();
                    shapeRange.Group();
                    shapeRange.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat);
                    Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
                }
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
            finally
            {
                ComObjectHelper.Release(ref cloudPart);
                ComObjectHelper.Release(ref hatchArea);
                ComObjectHelper.Release(ref shapeRange);
                ComObjectHelper.Release(ref selectedRange);
            }
        }

        public void CreateAreaHatching()
        {
            Excel.Range selectedRange = null;
            Excel.Areas selectedAreas = null;
            Excel.Range singleArea = null;
            Excel.Shape hatchArea = null;
            try
            {
                if (ErrorHandler.IsEnabled(true) == false)
                {
                    return;
                }
                ErrorHandler.CreateLogRecord();
                selectedRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                selectedAreas = selectedRange.Areas;
                if (selectedAreas.Count > 1)
                {
                    for (int i = 1; i <= selectedAreas.Count; i++)
                    {
                        singleArea = selectedAreas.Item[i];
                        hatchArea = CreateHatchArea(singleArea.Left, singleArea.Top, singleArea.Height, singleArea.Width);
                        ComObjectHelper.Release(ref hatchArea);
                        ComObjectHelper.Release(ref singleArea);
                    }
                }
                else
                {
                    hatchArea = CreateHatchArea(selectedRange.Left, selectedRange.Top, selectedRange.Height, selectedRange.Width);
                }

            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
            finally
            {
                ComObjectHelper.Release(ref hatchArea);
                ComObjectHelper.Release(ref singleArea);
                ComObjectHelper.Release(ref selectedAreas);
                ComObjectHelper.Release(ref selectedRange);
            }
        }

        public void SelectLineColor()
        {
            ErrorHandler.CreateLogRecord();
            SelectColor();
        }

        public void RemoveLastShape()
        {
            Excel.Worksheet xlWorkSheet = null;
            Excel.Shapes shapes = null;
            try
            {
                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsActiveDocument(true) == false)
                {
                    return;
                }
                DialogResult dialogResult = MessageBox.Show("Are you sure you would like to delete the last shape that has been created?", "Delete Last Shape?", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dialogResult == DialogResult.No)
                {
                    return;
                }
                else if (dialogResult == DialogResult.Yes)
                {
                    xlWorkSheet = Globals.ThisAddIn.Application.ActiveSheet;
                    shapes = xlWorkSheet.Shapes;
                    string strShapeName = Properties.Settings.Default.Markup_LastShapeName;
                    for (int i = 1; i <= shapes.Count; i++)
                    {
                        Excel.Shape shape = null;
                        try
                        {
                            shape = shapes.Item(i);
                            if (shape.Name == strShapeName)
                            {
                                shape.Delete();
                                break;
                            }
                        }
                        finally
                        {
                            ComObjectHelper.Release(ref shape);
                        }
                    }
                }
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                ComObjectHelper.Release(ref shapes);
                ComObjectHelper.Release(ref xlWorkSheet);
            }
        }

        public void RemoveAllShapes()
        {
            Excel.Worksheet xlWorkSheet = null;
            Excel.Shapes shapes = null;
            try
            {

                ErrorHandler.CreateLogRecord();
                if (ErrorHandler.IsActiveDocument(true) == false)
                {
                    return;
                }
                DialogResult dialogResult = MessageBox.Show("Are you sure you would like to delete all the shapes in the active worksheet?", "Delete All Shapes?", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dialogResult == DialogResult.No)
                {
                    return;
                }
                else if (dialogResult == DialogResult.Yes)
                {
                    xlWorkSheet = Globals.ThisAddIn.Application.ActiveSheet;
                    shapes = xlWorkSheet.Shapes;
                    for (int i = shapes.Count; i >= 1; i--)
                    {
                        Excel.Shape shape = null;
                        try
                        {
                            shape = shapes.Item(i);
                            if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup || shape.Type == Microsoft.Office.Core.MsoShapeType.msoLine || shape.Type == Microsoft.Office.Core.MsoShapeType.msoFreeform)
                            {
                                string shapeName = shape.Name;
                                if (shapeName.Contains(AssemblyInfo.Title.ToLower()))
                                {
                                    shape.Delete();
                                }
                            }
                        }
                        finally
                        {
                            ComObjectHelper.Release(ref shape);
                        }
                    }
                }
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
            }
            finally
            {
                ComObjectHelper.Release(ref shapes);
                ComObjectHelper.Release(ref xlWorkSheet);
            }

        }

        public void OpenSettings()
        {
            try
            {
                if (myTaskPaneSettings != null)
                {
                    if (myTaskPaneSettings.Visible == true)
                    {
                        myTaskPaneSettings.Visible = false;
                    }
                    else
                    {
                        myTaskPaneSettings.Visible = true;
                    }
                }
                else
                {
                    mySettings = new TaskPane.Settings(settingsService, InvalidateRibbon);
                    myTaskPaneSettings = Globals.ThisAddIn.CustomTaskPanes.Add(mySettings, "Settings for " + Scripts.AssemblyInfo.Title);
                    myTaskPaneSettings.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    myTaskPaneSettings.DockPositionRestrict = Office.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                    myTaskPaneSettings.Width = 675;
                    myTaskPaneSettings.Visible = true;
                }

            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
            }
        }

        public void OpenReadMe()
        {
            ErrorHandler.CreateLogRecord();
            System.Diagnostics.Process.Start(Properties.Settings.Default.App_PathReadMe);

        }

        public void OpenNewIssue()
        {
            ErrorHandler.CreateLogRecord();
            System.Diagnostics.Process.Start(Properties.Settings.Default.App_PathNewIssue);

        }

		#endregion

		#region | Subroutines |

		public Excel.Shape CreateArc(double x1, double y1, double x2, double y2, double length)
		{
			Excel.Shape cloudArc = null;
			Excel.Worksheet activeWorksheet = null;
			Excel.Shapes shapes = null;
			object selectionObject = null;
			dynamic selection = null;
			Excel.Interior interior = null;
			try
            {
                string shapeName = AssemblyInfo.Title.ToLower();
                float[,] arcArray = ShapeGeometry.CreateCloudArc(x1, y1, x2, y2);
                activeWorksheet = Globals.ThisAddIn.Application.ActiveSheet;
                shapes = activeWorksheet.Shapes;
                cloudArc = shapes.AddPolyline(arcArray);
                cloudArc.Select();
                cloudArc.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + lineNumber.ToString();
                lineNumber += 1;
                selectionObject = Globals.ThisAddIn.Application.Selection;
                selection = selectionObject;
                interior = selection.Interior;
                interior.Pattern = Excel.Constants.xlNone;
                SetLineColor();
                return cloudArc;

            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ComObjectHelper.Release(ref cloudArc);
                throw;
            }
            finally
            {
                ComObjectHelper.Release(ref interior);
                ComObjectHelper.Release(ref selectionObject);
                ComObjectHelper.Release(ref shapes);
                ComObjectHelper.Release(ref activeWorksheet);
            }
        }

        public Excel.Shape CreateCloudLine(double x1, double y1, double x2, double y2)
        {
            Excel.Shape cloudArc = null;
            Excel.Shape cloudLine = null;
            Excel.ShapeRange shapeRange = null;
            try
            {
                string shapeName = AssemblyInfo.Title.ToLower();
                double length = Properties.Settings.Default.Markup_ShapeLineSpacing;
                List<ShapeLine> lineSegments = ShapeGeometry.GetCloudLineSegments(x1, y1, x2, y2, length);
                object[] shapes = new object[lineSegments.Count];
                for (int i = 0; i < lineSegments.Count; i++)
                {
                    ShapeLine segment = lineSegments[i];
                    cloudArc = CreateArc(segment.X1, segment.Y1, segment.X2, segment.Y2, length);
                    shapes[i] = cloudArc.Name;
                    ComObjectHelper.Release(ref cloudArc);
                }
                shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes); //.Group();
                shapeRange.Group();
                shapeRange.Name = shapeName + new string(' ', 1)  + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + lineNumber.ToString();
                lineNumber += 1;
                cloudLine = Globals.ThisAddIn.Application.ActiveSheet.Shapes(shapeRange.Name);
                Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
                return cloudLine;
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return null;

            }
            finally
            {
                ComObjectHelper.Release(ref cloudArc);
                ComObjectHelper.Release(ref shapeRange);
            }
        }

        public Excel.Shape CreateCloudPart(string cloudPart)
        {
            if (ErrorHandler.IsEnabled(true) == false)
            {
                return null;
            }
            Excel.Shape cloudLineBottom = null;
            Excel.Shape cloudLineTop = null;
            Excel.Shape cloudLineLeft = null;
            Excel.Shape cloudLineRight = null;
            Excel.Shape cloudLine = null;
            Excel.ShapeRange shapeRange = null;
            Excel.Range selectedRange = null;
            try
            {
                selectedRange = Globals.ThisAddIn.Application.Selection as Excel.Range;
                double x = selectedRange.Left;
                double y = selectedRange.Top;
                double h = selectedRange.Height;
                double w = selectedRange.Width;

                if (cloudPart == "B" | cloudPart == "ALL")
                {
                    cloudLineBottom = CreateCloudLine(x, y + h, x + w, y + h);
                }
                if (cloudPart == "T" | cloudPart == "ALL")
                {
                    cloudLineTop = CreateCloudLine(x + w, y, x, y);
                }
                if (cloudPart == "L" | cloudPart == "ALL")
                {
                    cloudLineLeft = CreateCloudLine(x, y, x, y + h);
                }
                if (cloudPart == "R" | cloudPart == "ALL")
                {
                    cloudLineRight = CreateCloudLine(x + w, y + h, x + w, y);
                }

                if (cloudPart == "ALL" && cloudLineBottom != null && cloudLineTop != null && cloudLineLeft != null && cloudLineRight != null)
                {
                    string shapeName = AssemblyInfo.Title.ToLower();
                    object[] shapes = { cloudLineBottom.Name, cloudLineTop.Name, cloudLineLeft.Name, cloudLineRight.Name };
                    shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes); //.Group();
                    shapeRange.Group();
                    shapeRange.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat);
                    cloudLine = Globals.ThisAddIn.Application.ActiveSheet.Shapes(shapeRange.Name);
                    Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
                    return cloudLine;
                }
                else
                {
                    return null;
                }

            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return null;

            }
            finally
            {
                ComObjectHelper.Release(ref cloudLineBottom);
                ComObjectHelper.Release(ref cloudLineTop);
                ComObjectHelper.Release(ref cloudLineLeft);
                ComObjectHelper.Release(ref cloudLineRight);
                ComObjectHelper.Release(ref shapeRange);
                ComObjectHelper.Release(ref selectedRange);
            }

        }

		public Excel.Shape CreateHatchArea(double x, double y, double h, double w)
		{
			string shapeName = AssemblyInfo.Title.ToLower();
			double length = Properties.Settings.Default.Markup_ShapeLineSpacing;
			Excel.Shape hatchLine = null;
			Excel.Shape hatchArea = null;
			Excel.ShapeRange shapeRange = null;
			List<object> shapesList = new List<object>();
			try
			{
				List<ShapeLine> hatchLines = ShapeGeometry.GetHatchLines(x, y, h, w, length);
				foreach (ShapeLine line in hatchLines)
				{
					hatchLine = Globals.ThisAddIn.Application.ActiveSheet.Shapes.AddLine(
						Convert.ToSingle(line.X1), Convert.ToSingle(line.Y1),
						Convert.ToSingle(line.X2), Convert.ToSingle(line.Y2));
					hatchLine.Select();
					hatchLine.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat) + lineNumber.ToString();
					shapesList.Add(hatchLine.Name);
					SetLineColor();
					ComObjectHelper.Release(ref hatchLine);
					lineNumber += 1;
				}

				object[] shapes = shapesList.ToArray();
				shapeRange = Globals.ThisAddIn.Application.ActiveSheet.Shapes.Range(shapes);
				shapeRange.Group();
				shapeRange.Name = shapeName + new string(' ', 1) + DateTime.Now.ToString(Properties.Settings.Default.Markup_ShapeDateFormat);
				hatchArea = Globals.ThisAddIn.Application.ActiveSheet.Shapes(shapeRange.Name);
				Properties.Settings.Default.Markup_LastShapeName = shapeRange.Name;
				return hatchArea;
			}
			catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
			{
				ErrorHandler.DisplayMessage(ex);
				return null;
			}
			finally
			{
				ComObjectHelper.Release(ref shapeRange);
				ComObjectHelper.Release(ref hatchLine);
			}
		}

        public void SetLineColor()
        {
            Excel.ShapeRange selectedShapes = null;
            Excel.LineFormat line = null;
            Excel.ColorFormat foreColor = null;
            try
            {
                selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange;
                line = selectedShapes.Line;
                foreColor = line.ForeColor;
                line.Visible = Microsoft.Office.Core.MsoTriState.msoTrue;
                foreColor.RGB = System.Drawing.ColorTranslator.ToOle(Properties.Settings.Default.Markup_ShapeLineColor);
            }
            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);

            }
            finally
            {
                ComObjectHelper.Release(ref foreColor);
                ComObjectHelper.Release(ref line);
                ComObjectHelper.Release(ref selectedShapes);
            }

        }

        public System.Drawing.Color SelectColor()
        {
            Excel.ShapeRange selectedShapes = null;
            Excel.LineFormat line = null;
            Excel.ColorFormat foreColor = null;
            try
            {
                using (ColorDialog colorDlg = new ColorDialog())
                {
                    if (colorDlg.ShowDialog() == DialogResult.OK)
                    {
                        viewModel.SetLineColor(colorDlg.Color);
                    }
                }
                if (ErrorHandler.IsActiveSelection(false) == false)
                {
                    selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange;
                    line = selectedShapes.Line;
                    foreColor = line.ForeColor;
                    foreColor.RGB = System.Drawing.ColorTranslator.ToOle(Properties.Settings.Default.Markup_ShapeLineColor);
                }
                return Properties.Settings.Default.Markup_ShapeLineColor;
            }

            catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
            {
                ErrorHandler.DisplayMessage(ex);
                return System.Drawing.Color.Black;

            }
            finally
            {
                ComObjectHelper.Release(ref foreColor);
                ComObjectHelper.Release(ref line);
                ComObjectHelper.Release(ref selectedShapes);
            }
        }

        public void InvalidateRibbon()
        {
            if (ribbon != null)
            {
                ribbon.Invalidate();
            }
        }

		public void UpdateLineColor()
		{
				Excel.ShapeRange shapeObjects = null;
			try
			{
				if (ErrorHandler.IsActiveSelection() == false)
				{
					shapeObjects = Globals.ThisAddIn.Application.Selection.ShapeRange;
					for (int i = 1; i <= shapeObjects.Count; i++)
					{
						Excel.Shape shape = null;
						Excel.ShapeRange selectedShapes = null;
						Excel.LineFormat line = null;
						Excel.ColorFormat foreColor = null;
						Excel.Font font = null;
						try
						{
							shape = shapeObjects.Item(i);
							if (shape.Name.StartsWith("RevTri") && shape.Type != Microsoft.Office.Core.MsoShapeType.msoTextBox)
							{
								shape.Select();
								selectedShapes = Globals.ThisAddIn.Application.Selection.ShapeRange;
								line = selectedShapes.Line;
								foreColor = line.ForeColor;
								font = Globals.ThisAddIn.Application.Selection.Font;
								foreColor.RGB = System.Drawing.ColorTranslator.ToOle(Properties.Settings.Default.Markup_ShapeLineColor);
								font.Color = System.Drawing.ColorTranslator.ToOle(Properties.Settings.Default.Markup_ShapeLineColor);
							}
							else if (shape.Type != Microsoft.Office.Core.MsoShapeType.msoTextBox)
							{
								SetLineColor();
							}
						}
						finally
						{
							ComObjectHelper.Release(ref font);
							ComObjectHelper.Release(ref foreColor);
							ComObjectHelper.Release(ref line);
							ComObjectHelper.Release(ref selectedShapes);
							ComObjectHelper.Release(ref shape);
						}
					}
				}
			}
			catch (Exception ex) when (ErrorHandler.IsExpectedException(ex))
			{
				ErrorHandler.DisplayMessage(ex);

			}
			finally
			{
				ComObjectHelper.Release(ref shapeObjects);
			}
		}

        #endregion

    }

    public interface IRibbonSelectionState
    {
        bool CanMarkup { get; }
    }

    public interface IRibbonSettingsService
    {
        System.Drawing.Color LineColor { get; }
        string RevisionCharacter { get; }
        DateTime ReleaseDate { get; }
        void SetLineColor(System.Drawing.Color color);
        void SetRevisionCharacter(string character);
        void SaveChanges();
    }

    public interface IRibbonCommandService
    {
        void Execute(string controlId);
    }

    public sealed class ExcelRibbonSelectionState : IRibbonSelectionState
    {
        private readonly Func<Excel.Application> getApplication;

        public ExcelRibbonSelectionState(Func<Excel.Application> getApplication)
        {
            this.getApplication = getApplication ?? throw new ArgumentNullException(nameof(getApplication));
        }

        public bool CanMarkup
        {
            get
            {
                Excel.Application application = getApplication();
                Excel.Workbook workbook = null;
                Excel.Worksheet worksheet = null;
                Excel.Range range = null;
                try
                {
                    workbook = application.ActiveWorkbook;
                    if (workbook == null) return false;
                    worksheet = application.ActiveSheet as Excel.Worksheet;
                    if (worksheet == null) return false;
                    range = application.Selection as Excel.Range;
                    return range != null;
                }
                finally
                {
                    ComObjectHelper.Release(ref range);
                    ComObjectHelper.Release(ref worksheet);
                    ComObjectHelper.Release(ref workbook);
                }
            }
        }
    }

    public sealed class RibbonSettingsService : IRibbonSettingsService
    {
        public System.Drawing.Color LineColor => Properties.Settings.Default.Markup_ShapeLineColor;
        public string RevisionCharacter => Properties.Settings.Default.Markup_TriangleRevisionCharacter;
        public DateTime ReleaseDate => Properties.Settings.Default.App_ReleaseDate;

        public void SetLineColor(System.Drawing.Color color)
        {
            Properties.Settings.Default.Markup_ShapeLineColor = color;
            SaveChanges();
        }

        public void SetRevisionCharacter(string character)
        {
            if (string.IsNullOrEmpty(character)) return;
            Properties.Settings.Default.Markup_TriangleRevisionCharacter = character;
            SaveChanges();
        }

        public void SaveChanges()
        {
            Properties.Settings.Default.Save();
        }
    }

    public sealed class RibbonCommandDispatcher : IRibbonCommandService
    {
        private readonly Action<string> execute;

        public RibbonCommandDispatcher(Action<string> execute)
        {
            this.execute = execute ?? throw new ArgumentNullException(nameof(execute));
        }

        public void Execute(string controlId) => execute(controlId);
    }

    public sealed class RibbonViewModel
    {
        private readonly IRibbonSelectionState selectionState;
        private readonly IRibbonSettingsService settings;
        private readonly IRibbonCommandService commands;
        private readonly Action invalidate;

        public RibbonViewModel(IRibbonSelectionState selectionState, IRibbonSettingsService settings, IRibbonCommandService commands, Action invalidate)
        {
            this.selectionState = selectionState ?? throw new ArgumentNullException(nameof(selectionState));
            this.settings = settings ?? throw new ArgumentNullException(nameof(settings));
            this.commands = commands ?? throw new ArgumentNullException(nameof(commands));
            this.invalidate = invalidate ?? throw new ArgumentNullException(nameof(invalidate));
        }

        public string RevisionCharacter => settings.RevisionCharacter;
        public DateTime ReleaseDate => settings.ReleaseDate;

        public bool IsEnabled(string controlId)
        {
            switch (controlId)
            {
                case "btnRev": case "btnCloudAll": case "btnCloudHold": case "btnCloudHatch":
                case "btnAreaHatch": case "btnCloudPartLeft": case "btnCloudPartRight":
                case "btnCloudPartTop": case "btnCloudPartBottom":
                    return selectionState.CanMarkup;
                default:
                    return false;
            }
        }

        public void Execute(string controlId) => commands.Execute(controlId);

        public void SetColorByIndex(int index)
        {
            switch (index)
            {
                case 0: SetLineColor(System.Drawing.Color.Black); break;
                case 1: SetLineColor(System.Drawing.Color.Blue); break;
                case 2: SetLineColor(System.Drawing.Color.Red); break;
                case 3: SetLineColor(System.Drawing.Color.Green); break;
                default: SetLineColor(System.Drawing.Color.Black); break;
            }
        }

        public void SetLineColor(System.Drawing.Color color)
        {
            settings.SetLineColor(color);
            invalidate();
        }

        public void SetRevisionCharacter(string character)
        {
            settings.SetRevisionCharacter(character);
            invalidate();
        }
    }

    public struct ShapeLine
    {
        public ShapeLine(double x1, double y1, double x2, double y2)
        {
            X1 = x1;
            Y1 = y1;
            X2 = x2;
            Y2 = y2;
        }

        public double X1 { get; private set; }
        public double Y1 { get; private set; }
        public double X2 { get; private set; }
        public double Y2 { get; private set; }
    }

    public sealed class TriangleGeometry
    {
        internal TriangleGeometry(double left, double width, float[,] points)
        {
            Left = left;
            Width = width;
            Points = points;
        }

        public double Left { get; private set; }
        public double Width { get; private set; }
        public float[,] Points { get; private set; }
    }

    public static class ShapeGeometry
    {
        public static TriangleGeometry CreateTriangle(double left, double top, double selectionWidth, double height, bool centerHorizontally)
        {
            double width = Convert.ToInt32(height * 2.2 / Math.Sqrt(3));
            if (centerHorizontally && selectionWidth > width)
            {
                left += (selectionWidth - width) / 2;
            }

            float[,] points =
            {
                { Convert.ToSingle(left + width / 2), Convert.ToSingle(top) },
                { Convert.ToSingle(left), Convert.ToSingle(top + height) },
                { Convert.ToSingle(left + width), Convert.ToSingle(top + height) },
                { Convert.ToSingle(left + width / 2), Convert.ToSingle(top) }
            };

            return new TriangleGeometry(left, width, points);
        }

        public static List<ShapeLine> GetCloudLineSegments(double x1, double y1, double x2, double y2, double spacing)
        {
            ValidateSpacing(spacing);
            double dx = x2 - x1;
            double dy = y2 - y1;
            double distance = Math.Sqrt(dx * dx + dy * dy);
            int segmentCount = Convert.ToInt32(Math.Ceiling(distance / spacing));
            if (segmentCount < 2)
            {
                segmentCount = 2;
            }

            double deltaX = dx / segmentCount;
            double deltaY = dy / segmentCount;
            List<ShapeLine> segments = new List<ShapeLine>(segmentCount);
            double startX = x1;
            double startY = y1;
            for (int i = 0; i < segmentCount; i++)
            {
                double endX = startX + deltaX;
                double endY = startY + deltaY;
                segments.Add(new ShapeLine(startX, startY, endX, endY));
                startX = endX;
                startY = endY;
            }

            return segments;
        }

        public static float[,] CreateCloudArc(double x1, double y1, double x2, double y2)
        {
            const int angleDegrees = 60;
            const int segments = 6;
            float[,] points = new float[segments + 1, 2];
            double theta = angleDegrees * Math.PI / 180;
            double midpointX = (x1 + x2) / 2;
            double midpointY = (y1 + y2) / 2;
            double deltaX = x2 - x1;
            double deltaY = y2 - y1;
            double distance = Math.Sqrt(deltaX * deltaX + deltaY * deltaY);
            double radius = distance / 2 / Math.Sin(theta / 2);
            double centerX = midpointX + deltaY / (2 * Math.Tan(theta / 2));
            double centerY = midpointY - deltaX / (2 * Math.Tan(theta / 2));
            double deltaTheta = theta / segments;
            points[0, 0] = Convert.ToSingle(x1);
            points[0, 1] = Convert.ToSingle(y1);
            double arcAngle = Math.Atan2(y1 - centerY, x1 - centerX) - deltaTheta;
            for (int i = 1; i < segments; i++)
            {
                points[i, 0] = Convert.ToSingle(centerX + radius * Math.Cos(arcAngle));
                points[i, 1] = Convert.ToSingle(centerY + radius * Math.Sin(arcAngle));
                arcAngle -= deltaTheta;
            }

            points[segments, 0] = Convert.ToSingle(x2);
            points[segments, 1] = Convert.ToSingle(y2);
            return points;
        }

        public static List<ShapeLine> GetHatchLines(double x, double y, double height, double width, double spacing)
        {
            ValidateSpacing(spacing);
            double left = x;
            double right = x + width;
            double top = y;
            double bottom = y + height;
            double offset = ((Math.Floor((x + y) / spacing)) + 1) * spacing - (x + y);
            double xPosition = x + offset;
            double yPosition = top + offset;
            List<ShapeLine> lines = new List<ShapeLine>();

            if (width >= height)
            {
                while (xPosition < right + height)
                {
                    double startX;
                    double startY;
                    double endX;
                    double endY;
                    if (xPosition - left < bottom - top)
                    {
                        startX = xPosition;
                        startY = top;
                        endX = left;
                        endY = top + (startX - left);
                    }
                    else if (xPosition <= right)
                    {
                        startX = xPosition;
                        startY = top;
                        endX = startX - height;
                        endY = bottom;
                    }
                    else
                    {
                        endX = xPosition - height;
                        endY = bottom;
                        startX = right;
                        startY = bottom - (right - endX);
                    }

                    lines.Add(new ShapeLine(startX, startY, endX, endY));
                    xPosition += spacing;
                }
            }
            else
            {
                while (yPosition < bottom + width)
                {
                    double startX;
                    double startY;
                    double endX;
                    double endY;
                    if (yPosition - top < width)
                    {
                        endX = left;
                        endY = yPosition;
                        startX = left + (endY - top);
                        startY = top;
                    }
                    else if (yPosition <= bottom)
                    {
                        endX = left;
                        endY = yPosition;
                        startX = right;
                        startY = endY - width;
                    }
                    else
                    {
                        startX = right;
                        endX = left + (yPosition - bottom);
                        endY = bottom;
                        startY = bottom - (right - endX);
                    }

                    lines.Add(new ShapeLine(startX, startY, endX, endY));
                    yPosition += spacing;
                }
            }

            return lines;
        }

        private static void ValidateSpacing(double spacing)
        {
            if (spacing <= 0 || double.IsNaN(spacing) || double.IsInfinity(spacing))
            {
                throw new ArgumentOutOfRangeException(nameof(spacing), "Spacing must be a positive finite number.");
            }
        }
    }

    public static class ExcelSelectionState
    {
        public static bool HasActiveWorksheet(bool hasActiveWorkbook, bool hasActiveWorksheet)
        {
            return hasActiveWorkbook && hasActiveWorksheet;
        }

        public static bool CanEnableMarkup(bool hasActiveWorksheet, bool hasRangeSelection, bool isEditingCell)
        {
            return hasActiveWorksheet && hasRangeSelection && !isEditingCell;
        }
    }
}
