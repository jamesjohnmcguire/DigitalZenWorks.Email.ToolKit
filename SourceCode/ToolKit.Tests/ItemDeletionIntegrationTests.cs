/////////////////////////////////////////////////////////////////////////////
// <copyright file="ItemDeletionIntegrationTests.cs"
// company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.IO;
using System.Threading;
using DigitalZenWorks.CommandLine.Commands;
using DigitalZenWorks.Email.ToolKit.Application;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Exercises single item deletion against real test-owned PSTs.
/// </summary>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class ItemDeletionIntegrationTests
{
	/// <summary>
	/// Verifies the command deletes the item named by its entry ID.
	/// </summary>
	[Test]
	public void DeleteCommandDeletesItem()
	{
		using DuplicateTestData data = new();
		string deleteId = CreateMail(data);
		OutlookConnection connection = new(data.Session);
		FakeOutlookFactory factory = new();
		factory.IsAvailable = true;
		factory.Connection = connection;
		OutlookService service = new();
		Assert.That(service.Connect(factory), Is.True);
		CommandOption entryId = new("i", "entry-id", true);
		entryId.Parameter = deleteId;
		Command command = new("delete", [entryId], [data.StorePath]);

		int result = Commands.DeleteItem(service, command);

		Assert.That(result, Is.Zero);
		Assert.That(data.GetItemIds(), Is.Empty);
		Assert.That(data.GetDeletedCount(), Is.EqualTo(1));
	}

	/// <summary>
	/// Verifies only the identified item moves to Deleted Items.
	/// </summary>
	[Test]
	public void DeleteItemMovesOnlyThatItemToDeletedItems()
	{
		using DuplicateTestData data = new();
		string deleteId = CreateMail(data);
		string keepId = CreateMail(data);
		OutlookStore store = OutlookStore.FromSession(data.Session);

		bool result = store.DeleteItem(data.StorePath, deleteId);

		Assert.That(result, Is.True);
		Assert.That(data.GetItemIds(), Is.EquivalentTo(new[] { keepId }));
		Assert.That(data.GetDeletedCount(), Is.EqualTo(1));
	}

	/// <summary>
	/// Verifies deletion requires the source PST to be attached.
	/// </summary>
	[Test]
	public void DeleteItemRefusesDetachedStore()
	{
		using DuplicateTestData data = new();
		string entryId = CreateMail(data);
		OutlookStore store = OutlookStore.FromSession(data.Session);
		Assert.That(data.Session.RemoveStore(data.StorePath), Is.True);

		bool result = store.DeleteItem(data.StorePath, entryId);

		Assert.That(result, Is.False);
		Assert.That(data.Session.RemoveStore(data.StorePath), Is.False);
	}

	/// <summary>
	/// Verifies an item in a different store is not deleted.
	/// </summary>
	[Test]
	public void DeleteItemRefusesItemFromAnotherStore()
	{
		using DuplicateTestData data = new();
		using DuplicateTestData other = new();
		string otherId = CreateMail(other);
		OutlookStore store = OutlookStore.FromSession(data.Session);

		bool result = store.DeleteItem(data.StorePath, otherId);

		Assert.That(result, Is.False);
		Assert.That(other.GetItemIds(), Is.EquivalentTo(new[] { otherId }));
		Assert.That(other.GetDeletedCount(), Is.Zero);
	}

	/// <summary>
	/// Verifies an unknown entry ID is reported as a failure.
	/// </summary>
	[Test]
	public void DeleteItemReportsUnknownEntryId()
	{
		using DuplicateTestData data = new();
		string keepId = CreateMail(data);
		OutlookStore store = OutlookStore.FromSession(data.Session);

		bool result = store.DeleteItem(data.StorePath, "0000");

		Assert.That(result, Is.False);
		Assert.That(data.GetItemIds(), Is.EquivalentTo(new[] { keepId }));
	}

	/// <summary>
	/// Verifies a missing PST is not created.
	/// </summary>
	[Test]
	public void DeleteItemDoesNotCreateMissingStore()
	{
		using DuplicateTestData data = new();
		string path = Path.Combine(
			Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pst");
		OutlookStore store = OutlookStore.FromSession(data.Session);

		bool result = store.DeleteItem(path, "0000");

		Assert.That(result, Is.False);
		Assert.That(File.Exists(path), Is.False);
	}

	private static string CreateMail(DuplicateTestData data)
	{
		Outlook.MailItem mail = data.CreateMail();
		string entryId = mail.EntryID;
		DuplicateTestData.Release(mail);

		return entryId;
	}
}
