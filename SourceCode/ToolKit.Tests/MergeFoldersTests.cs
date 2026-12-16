/////////////////////////////////////////////////////////////////////////////
// <copyright file="MergeFoldersTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Checks folder merging and its dry run in isolated PSTs.
/// </summary>
/// <remarks>Account overloads are not called, as they would process every
/// store attached to the profile. Counts are read through new collections,
/// as the collection used for Add can report a stale count.</remarks>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class MergeFoldersTests
{
	/// <summary>A real merge must still remove the empty folder.</summary>
	/// <param name="useAsync">Whether to use asynchronous merging.</param>
	/// <returns>The asynchronous test.</returns>
	[TestCase(false)]
	[TestCase(true)]
	public async Task MergeFoldersDeletesEmptyDeletedFolder(bool useAsync)
	{
		using OutlookTestContext context = new();
		OutlookSession session = new(context.NameSpace);
		Outlook.MAPIFolder root = OpenTestRoot(context, session);
		Outlook.MAPIFolder parent =
			CreateNestedFolder(context, root, "Deleted Items");

		await MergeAsync(session, root, useAsync, false).ConfigureAwait(true);

		// Outlook can briefly report a deleted folder after Delete returns.
		Assert.That(() => CountFolders(parent), Is.Zero.After(2000, 50));
	}

	/// <summary>A dry run must preserve the empty folder.</summary>
	/// <param name="folderName">The name of the nested folder.</param>
	/// <param name="useAsync">Whether to use asynchronous merging.</param>
	/// <returns>The asynchronous test.</returns>
	[TestCase("Deleted Items", false)]
	[TestCase("Deleted Items", true)]
	[TestCase("Deleted Messages", false)]
	[TestCase("Deleted Messages", true)]
	public async Task MergeFoldersDryRunPreservesEmptyDeletedFolder(
		string folderName, bool useAsync)
	{
		using OutlookTestContext context = new();
		OutlookSession session = new(context.NameSpace);
		Outlook.MAPIFolder root = OpenTestRoot(context, session);
		Outlook.MAPIFolder parent =
			CreateNestedFolder(context, root, folderName);

		await MergeAsync(session, root, useAsync, true).ConfigureAwait(true);

		Assert.That(CountFolders(parent), Is.EqualTo(1));
	}

	private static int CountFolders(Outlook.MAPIFolder parent)
	{
		Outlook.Folders folders = parent.Folders;

		try
		{
			return folders.Count;
		}
		finally
		{
			Marshal.ReleaseComObject(folders);
		}
	}

	private static Outlook.MAPIFolder CreateNestedFolder(
		OutlookTestContext context, Outlook.MAPIFolder root, string name)
	{
		Outlook.Folders topFolders = root.Folders;
		context.Track(topFolders);

		Outlook.MAPIFolder parent = topFolders.Add("Projects");
		context.Track(parent);

		Outlook.Folders nestedFolders = parent.Folders;
		context.Track(nestedFolders);

		Outlook.MAPIFolder nested = nestedFolders.Add(name);
		context.Track(nested);

		Assert.That(CountFolders(parent), Is.EqualTo(1));

		return parent;
	}

	private static async Task MergeAsync(
		OutlookSession session,
		Outlook.MAPIFolder root,
		bool useAsync,
		bool dryRun)
	{
		OutlookFolder merger = new(session);

		if (useAsync == true)
		{
			await merger.MergeFoldersAsync(root, dryRun).ConfigureAwait(true);
		}
		else
		{
			RunSynchronousMerge(merger, root, dryRun);
		}
	}

	private static Outlook.MAPIFolder OpenTestRoot(
		OutlookTestContext context, OutlookSession session)
	{
		string path = context.StorePath("merge.pst");
		Outlook.Store store = session.GetStore(path)!;
		context.Track(store);

		Outlook.MAPIFolder root = store.GetRootFolder();
		context.Track(root);

		return root;
	}

	private static void RunSynchronousMerge(
		OutlookFolder merger, Outlook.MAPIFolder root, bool dryRun)
	{
		merger.MergeFolders(root, dryRun);
	}
}
