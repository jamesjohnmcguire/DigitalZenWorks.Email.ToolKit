/////////////////////////////////////////////////////////////////////////////
// <copyright file="RemoveFolderTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Checks that folder removal acts on the folder that was checked.
/// </summary>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class RemoveFolderTests
{
	/// <summary>
	/// An index naming another folder must not cause its removal.
	/// </summary>
	/// <remarks>Compares the whole outcome, so a failure shows which folder
	/// was removed and where it went. Removal by Folders.Remove is permanent,
	/// so nothing is expected in Deleted Items.</remarks>
	[Test]
	public void RemoveFolderIgnoresIndexOfAnotherFolder()
	{
		using OutlookTestContext context = new();
		OutlookSession session = new(context.NameSpace);

		string path = context.StorePath("remove-folder.pst");
		Outlook.Store store = session.GetStore(path)!;
		context.Track(store);

		Outlook.MAPIFolder root = store.GetRootFolder();
		context.Track(root);

		Outlook.MAPIFolder deleted = store.GetDefaultFolder(
			Outlook.OlDefaultFolders.olFolderDeletedItems);
		context.Track(deleted);

		Outlook.Folders topFolders = root.Folders;
		context.Track(topFolders);

		Outlook.MAPIFolder parent = topFolders.Add("Projects");
		context.Track(parent);

		Outlook.Folders children = parent.Folders;
		context.Track(children);

		Outlook.MAPIFolder empty = children.Add("Empty");
		context.Track(empty);

		Outlook.MAPIFolder occupied = children.Add("Occupied");
		context.Track(occupied);

		AddPost(occupied);

		Assert.That(
			() => DescribeFolders(parent),
			Is.EqualTo("Empty (1 of 2): 0, Occupied (2 of 2): 1")
				.After(2000, 50));

		OutlookFolder.RemoveFolder(empty, 2, false);

		string expected = "Projects: [Occupied (1 of 1): 1]; " +
			"Deleted Items: []";

		Assert.That(
			() => "Projects: [" + DescribeFolders(parent) + "]; " +
				"Deleted Items: [" + DescribeFolders(deleted) + "]",
			Is.EqualTo(expected).After(2000, 50));
	}

	private static void AddPost(Outlook.MAPIFolder folder)
	{
		Outlook.Items items = folder.Items;

		try
		{
			Outlook.PostItem post = (Outlook.PostItem)items.Add(
				Outlook.OlItemType.olPostItem);

			try
			{
				post.Subject = "Must survive removal of a sibling";
				post.Save();
			}
			finally
			{
				Marshal.ReleaseComObject(post);
			}
		}
		finally
		{
			Marshal.ReleaseComObject(items);
		}
	}

	private static string DescribeFolders(Outlook.MAPIFolder parent)
	{
		List<string> descriptions = new();
		Outlook.Folders folders = parent.Folders;

		try
		{
			int count = folders.Count;

			for (int index = 1; index <= count; index++)
			{
				Outlook.MAPIFolder folder = folders[index];
				Outlook.Items items = folder.Items;

				try
				{
					string description = FormattableString.Invariant(
						$"{folder.Name} ({index} of {count}): {items.Count}");
					descriptions.Add(description);
				}
				finally
				{
					Marshal.ReleaseComObject(items);
					Marshal.ReleaseComObject(folder);
				}
			}
		}
		finally
		{
			Marshal.ReleaseComObject(folders);
		}

		string result = string.Join(", ", descriptions);

		return result;
	}
}
