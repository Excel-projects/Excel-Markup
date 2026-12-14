using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Markup.Scripts;

namespace Markup.Tests
{
	[TestClass]
	public sealed class HatchGeometryTests
	{
		[TestMethod]
		public void HatchLines_ForWideSelectionRunFromTopToBottomAcrossBounds()
		{
			var lines = ShapeGeometry.GetHatchLines(0, 0, 4, 10, 2);

			Assert.AreEqual(6, lines.Count);
			Assert.AreEqual(2, lines[0].X1, 0.0001);
			Assert.AreEqual(0, lines[0].Y1, 0.0001);
			Assert.AreEqual(0, lines[0].X2, 0.0001);
			Assert.AreEqual(2, lines[0].Y2, 0.0001);
			Assert.AreEqual(10, lines[lines.Count - 1].X1, 0.0001);
			Assert.AreEqual(2, lines[lines.Count - 1].Y1, 0.0001);
			Assert.AreEqual(8, lines[lines.Count - 1].X2, 0.0001);
			Assert.AreEqual(4, lines[lines.Count - 1].Y2, 0.0001);
		}

		[TestMethod]
		public void HatchLines_ForTallSelectionRunAcrossBoundsInOppositeBranch()
		{
			var lines = ShapeGeometry.GetHatchLines(0, 0, 10, 4, 2);

			Assert.AreEqual(6, lines.Count);
			Assert.AreEqual(2, lines[0].X1, 0.0001);
			Assert.AreEqual(0, lines[0].Y1, 0.0001);
			Assert.AreEqual(0, lines[0].X2, 0.0001);
			Assert.AreEqual(2, lines[0].Y2, 0.0001);
			Assert.AreEqual(4, lines[lines.Count - 1].X1, 0.0001);
			Assert.AreEqual(8, lines[lines.Count - 1].Y1, 0.0001);
			Assert.AreEqual(2, lines[lines.Count - 1].X2, 0.0001);
			Assert.AreEqual(10, lines[lines.Count - 1].Y2, 0.0001);
		}

		[TestMethod]
		public void HatchLines_RejectsInvalidSpacing()
		{
			bool threwExpectedException = false;
			try
			{
				ShapeGeometry.GetHatchLines(0, 0, 4, 10, -1);
			}
			catch (ArgumentOutOfRangeException)
			{
				threwExpectedException = true;
			}

			Assert.IsTrue(threwExpectedException);
		}
	}
}
