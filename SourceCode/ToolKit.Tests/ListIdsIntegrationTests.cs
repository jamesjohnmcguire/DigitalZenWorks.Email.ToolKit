/////////////////////////////////////////////////////////////////////////////
// <copyright file="ListIdsIntegrationTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Exercises entry ID listing against real test-owned PSTs.
/// </summary>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class ListIdsIntegrationTests
{
	/// <summary>
	/// Verifies listing items in an attached or detached PST.
	/// </summary>
	/// <param name="detachFirst">Whether to detach the PST before listing.</param>
	[TestCase(false)]
	[TestCase(true)]
	public void GetIdsListsFolderItems(bool detachFirst)
	{
		using DuplicateTestData data = new();
		Outlook.MailItem mail = data.CreateMail();
		string entryId = mail.EntryID;
		DuplicateTestData.Release(mail);
		if (detachFirst == true)
		{
			Assert.That(data.Session.RemoveStore(data.StorePath), Is.True);
		}

		OutlookStore store = OutlookStore.FromSession(data.Session);

		IList<string> entryIds =
			store.GetIds(data.StorePath, "Candidates");

		Assert.That(entryIds, Has.Count.EqualTo(1));
		Assert.That(entryIds[0], Does.StartWith(entryId + " - "));
	}

	/// <summary>
	/// Verifies no folder path selects the root folder.
	/// </summary>
	[Test]
	public void GetIdsAcceptsNoFolderPath()
	{
		using DuplicateTestData data = new();
		OutlookStore store = OutlookStore.FromSession(data.Session);

		IList<string> entryIds = store.GetIds(data.StorePath, null);

		Assert.That(entryIds, Is.Empty);
	}

	/// <summary>
	/// Verifies a missing folder is reported and not created.
	/// </summary>
	[Test]
	public void GetIdsDoesNotCreateMissingFolder()
	{
		using DuplicateTestData data = new();
		Outlook.MAPIFolder folder = data.OpenFolder();
		Outlook.Folders children = folder.Folders;
		OutlookStore store = OutlookStore.FromSession(data.Session);

		try
		{
			Assert.Throws<COMException>(() =>
				store.GetIds(data.StorePath, "Candidates/Missing"));
			Assert.That(children.Count, Is.Zero);
		}
		finally
		{
			DuplicateTestData.Release(children, folder);
		}
	}

	/// <summary>
	/// Verifies a missing PST is reported and not created.
	/// </summary>
	[Test]
	public void GetIdsDoesNotCreateMissingStore()
	{
		using DuplicateTestData data = new();
		string path = Path.Combine(
			Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pst");
		OutlookStore store = OutlookStore.FromSession(data.Session);

		Assert.Throws<InvalidOperationException>(() =>
			store.GetIds(path, "Candidates"));
		Assert.That(File.Exists(path), Is.False);
	}
}
