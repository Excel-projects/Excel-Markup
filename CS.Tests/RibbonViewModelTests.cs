using System;
using System.Drawing;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Markup.Scripts;

namespace Markup.Tests
{
	[TestClass]
	public sealed class RibbonViewModelTests
	{
		[TestMethod]
		public void IsEnabled_UsesInjectedSelectionStateAndOnlyMarkupControls()
		{
			var selection = new FakeSelectionState { CanMarkup = true };
			var viewModel = CreateViewModel(selection, new FakeSettingsService(), new FakeCommandService(), () => { });

			Assert.IsTrue(viewModel.IsEnabled("btnRev"));
			Assert.IsFalse(viewModel.IsEnabled("btnSettings"));

			selection.CanMarkup = false;
			Assert.IsFalse(viewModel.IsEnabled("btnRev"));
		}

		[TestMethod]
		public void Execute_ForwardsTheCommandToInjectedService()
		{
			var commands = new FakeCommandService();
			var viewModel = CreateViewModel(new FakeSelectionState(), new FakeSettingsService(), commands, () => { });

			viewModel.Execute("btnCloudAll");

			Assert.AreEqual("btnCloudAll", commands.LastCommand);
		}

		[TestMethod]
		public void SettingRibbonValues_PersistsAndInvalidates()
		{
			var settings = new FakeSettingsService();
			var invalidationCount = 0;
			var viewModel = CreateViewModel(new FakeSelectionState(), settings, new FakeCommandService(), () => invalidationCount++);

			viewModel.SetColorByIndex(2);
			viewModel.SetRevisionCharacter("R");

			Assert.AreEqual(Color.Red, settings.LineColor);
			Assert.AreEqual("R", settings.RevisionCharacter);
			Assert.AreEqual(2, settings.SaveCount);
			Assert.AreEqual(2, invalidationCount);
		}

		private static RibbonViewModel CreateViewModel(IRibbonSelectionState selection, IRibbonSettingsService settings, IRibbonCommandService commands, Action invalidate)
		{
			return new RibbonViewModel(selection, settings, commands, invalidate);
		}

		private sealed class FakeSelectionState : IRibbonSelectionState
		{
			public bool CanMarkup { get; set; }
		}

		private sealed class FakeSettingsService : IRibbonSettingsService
		{
			public Color LineColor { get; private set; }
			public string RevisionCharacter { get; private set; } = "A";
			public DateTime ReleaseDate => new DateTime(2026, 12, 15);
			public int SaveCount { get; private set; }

			public void SetLineColor(Color color)
			{
				LineColor = color;
				SaveChanges();
			}

			public void SetRevisionCharacter(string character)
			{
				RevisionCharacter = character;
				SaveChanges();
			}

			public void SaveChanges()
			{
				SaveCount++;
			}
		}

		private sealed class FakeCommandService : IRibbonCommandService
		{
			public string LastCommand { get; private set; }

			public void Execute(string controlId)
			{
				LastCommand = controlId;
			}
		}
	}
}
