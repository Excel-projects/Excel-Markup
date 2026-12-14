using System;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Markup.Scripts;

namespace Markup.Tests
{
	[TestClass]
	public sealed class CloudGeometryTests
	{
		[TestMethod]
		public void CloudLineSegments_SplitLineByConfiguredSpacing()
		{
			var segments = ShapeGeometry.GetCloudLineSegments(0, 0, 25, 0, 10);

			Assert.AreEqual(3, segments.Count);
			Assert.AreEqual(0, segments[0].X1, 0.0001);
			Assert.AreEqual(25, segments[segments.Count - 1].X2, 0.0001);
			Assert.AreEqual(0, segments[segments.Count - 1].Y2, 0.0001);
		}

		[TestMethod]
		public void CloudLineSegments_UsesAtLeastTwoSegmentsForShortLines()
		{
			var segments = ShapeGeometry.GetCloudLineSegments(2, 3, 4, 3, 10);

			Assert.AreEqual(2, segments.Count);
			Assert.AreEqual(2, segments[0].X1, 0.0001);
			Assert.AreEqual(4, segments[1].X2, 0.0001);
		}

		[TestMethod]
		public void CloudArc_ContainsSevenPointsAndPreservesEndpoints()
		{
			float[,] points = ShapeGeometry.CreateCloudArc(1, 2, 11, 2);

			Assert.AreEqual(7, points.GetLength(0));
			Assert.AreEqual(2, points.GetLength(1));
			Assert.AreEqual(1f, points[0, 0], 0.0001f);
			Assert.AreEqual(2f, points[0, 1], 0.0001f);
			Assert.AreEqual(11f, points[6, 0], 0.0001f);
			Assert.AreEqual(2f, points[6, 1], 0.0001f);
			for (int i = 1; i < 6; i++)
			{
				Assert.IsTrue(float.IsNaN(points[i, 0]) == false);
				Assert.IsTrue(float.IsNaN(points[i, 1]) == false);
			}
		}

		[TestMethod]
		public void CloudGeometry_RejectsNonPositiveSpacing()
		{
			bool threwExpectedException = false;
			try
			{
				ShapeGeometry.GetCloudLineSegments(0, 0, 10, 0, 0);
			}
			catch (ArgumentOutOfRangeException)
			{
				threwExpectedException = true;
			}

			Assert.IsTrue(threwExpectedException);
		}
	}
}
