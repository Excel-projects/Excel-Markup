using Microsoft.VisualStudio.TestTools.UnitTesting;
using Markup.Scripts;

namespace Markup.Tests
{
	[TestClass]
	public sealed class TriangleGeometryTests
	{
		[TestMethod]
		public void Triangle_CentersInsideWideCenteredSelection()
		{
			TriangleGeometry triangle = ShapeGeometry.CreateTriangle(100, 20, 100, 10, true);

			Assert.AreEqual(13, triangle.Width, 0.0001);
			Assert.AreEqual(143.5, triangle.Left, 0.0001);
			Assert.AreEqual(150f, triangle.Points[0, 0], 0.0001f);
			Assert.AreEqual(20f, triangle.Points[0, 1], 0.0001f);
			Assert.AreEqual(143.5f, triangle.Points[1, 0], 0.0001f);
			Assert.AreEqual(30f, triangle.Points[1, 1], 0.0001f);
			Assert.AreEqual(156.5f, triangle.Points[2, 0], 0.0001f);
			Assert.AreEqual(30f, triangle.Points[2, 1], 0.0001f);
			Assert.AreEqual(triangle.Points[0, 0], triangle.Points[3, 0]);
			Assert.AreEqual(triangle.Points[0, 1], triangle.Points[3, 1]);
		}

		[TestMethod]
		public void Triangle_StaysLeftAlignedWhenSelectionIsNotCenteredOrWideEnough()
		{
			TriangleGeometry triangle = ShapeGeometry.CreateTriangle(12, 8, 5, 10, true);

			Assert.AreEqual(12, triangle.Left, 0.0001);
			Assert.AreEqual(12, triangle.Points[1, 0], 0.0001f);
			Assert.AreEqual(25, triangle.Points[2, 0], 0.0001f);
		}
	}
}
