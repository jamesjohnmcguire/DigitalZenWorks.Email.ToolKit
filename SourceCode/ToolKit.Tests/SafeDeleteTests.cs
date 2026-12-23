/////////////////////////////////////////////////////////////////////////////
// <copyright file="SafeDeleteTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Checks that folder deletion reports what Outlook actually did.
/// </summary>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class SafeDeleteTests
{
	/// <summary>
	/// Deleting repeated names must report both success and silent failure.
	/// </summary>
	/// <remarks>Uses one PST. Outlook has been observed to stop deleting
	/// after 19 folders of the same name reach Deleted Items. The test is
	/// inconclusive if Outlook does not reproduce a failure.</remarks>
	[Test]
	public void SafeDeleteReportsWhetherFolderWasRemoved()
	{
		const int attempts = 22;

		using OutlookTestContext context = new();
		OutlookSession session = new(context.NameSpace);

		string path = context.StorePath("safe-delete.pst");
		Outlook.Store store = session.GetStore(path)!;
		context.Track(store);

		Outlook.MAPIFolder root = store.GetRootFolder();
		context.Track(root);

		Outlook.Folders topFolders = root.Folders;
		context.Track(topFolders);

		int failures = 0;

		for (int index = 1; index <= attempts; index++)
		{
			Outlook.MAPIFolder parent = topFolders.Add("Parent " + index);
			context.Track(parent);

			Outlook.Folders folders = parent.Folders;
			context.Track(folders);

			Outlook.MAPIFolder folder = folders.Add("Same name");
			context.Track(folder);

			bool reported = OutlookFolder.SafeDelete(folder);
			bool removed = CountFolders(parent) == 0;

			if (reported == true && removed == false)
			{
				// Allow for a lagging count before calling it a false success.
				Assert.That(
					() => CountFolders(parent),
					Is.Zero.After(2000, 50),
					() => "Reported success on attempt " + index +
						", leaving: " + GetFolderNames(parent));
			}
			else
			{
				Assert.That(
					reported,
					Is.EqualTo(removed),
					() => "Wrong result on attempt " + index +
						", leaving: " + GetFolderNames(parent));
			}

			if (reported == false)
			{
				failures++;
			}
		}

		Assert.That(failures, Is.LessThan(attempts));
		Assume.That(
			failures,
			Is.GreaterThan(0),
			"Outlook did not reproduce a failed deletion.");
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

	private static string GetFolderNames(Outlook.MAPIFolder parent)
	{
		List<string> names = new();
		Outlook.Folders folders = parent.Folders;

		try
		{
			for (int index = 1; index <= folders.Count; index++)
			{
				Outlook.MAPIFolder folder = folders[index];

				try
				{
					names.Add("'" + folder.Name + "'");
				}
				finally
				{
					Marshal.ReleaseComObject(folder);
				}
			}
		}
		finally
		{
			Marshal.ReleaseComObject(folders);
		}

		string result = string.Join(", ", names);

		return result;
	}
}
