using Microsoft.VisualStudio.TestTools.UnitTesting;
using Markup.Scripts;

namespace Markup.Tests
{
	[TestClass]
	public sealed class ExcelSelectionStateTests
	{
		[TestMethod]
		public void HasActiveWorksheet_RequiresBothWorkbookAndWorksheet()
		{
			Assert.IsTrue(ExcelSelectionState.HasActiveWorksheet(true, true));
			Assert.IsFalse(ExcelSelectionState.HasActiveWorksheet(false, true));
			Assert.IsFalse(ExcelSelectionState.HasActiveWorksheet(true, false));
			Assert.IsFalse(ExcelSelectionState.HasActiveWorksheet(false, false));
		}

		[TestMethod]
		public void CanEnableMarkup_RequiresWorksheetAndRangeAndNotEditing()
		{
			Assert.IsTrue(ExcelSelectionState.CanEnableMarkup(true, true, false));
			Assert.IsFalse(ExcelSelectionState.CanEnableMarkup(false, true, false));
			Assert.IsFalse(ExcelSelectionState.CanEnableMarkup(true, false, false));
			Assert.IsFalse(ExcelSelectionState.CanEnableMarkup(true, true, true));
		}
	}
}
