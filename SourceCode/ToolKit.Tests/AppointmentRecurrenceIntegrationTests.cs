/////////////////////////////////////////////////////////////////////////////
// <copyright file="AppointmentRecurrenceIntegrationTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.Runtime.InteropServices;
using System.Threading;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Checks appointment hashes of recurring series in a temporary PST.
/// </summary>
/// <remarks>The appointments have no recipients or reminders. Each one is
/// saved only after Outlook places it in the temporary store. Hashing reads
/// bodies and names, so Outlook may display a security prompt.</remarks>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class AppointmentRecurrenceIntegrationTests
{
	/// <summary>
	/// Equal series must match, while different patterns must not.
	/// </summary>
	[Test]
	public void RecurrencePatternDistinguishesSeries()
	{
		using OutlookTestContext context = new();
		OutlookSession session = new(context.NameSpace);

		string path = context.StorePath("recurrence.pst");
		Outlook.Store store = session.GetStore(path)!;
		context.Track(store);

		Outlook.MAPIFolder root = store.GetRootFolder();
		context.Track(root);

		Outlook.Folders folders = root.Folders;
		context.Track(folders);

		Outlook.MAPIFolder calendar = folders.Add(
			"Recurrence", Outlook.OlDefaultFolders.olFolderCalendar);
		context.Track(calendar);

		string weekly = CreateAndHash(
			context, calendar, Outlook.OlRecurrenceType.olRecursWeekly);
		string weeklyCopy = CreateAndHash(
			context, calendar, Outlook.OlRecurrenceType.olRecursWeekly);
		string monthly = CreateAndHash(
			context, calendar, Outlook.OlRecurrenceType.olRecursMonthly);
		string single = CreateAndHash(context, calendar, null);
		string singleCopy = CreateAndHash(context, calendar, null);

		Assert.That(weeklyCopy, Is.EqualTo(weekly));
		Assert.That(monthly, Is.Not.EqualTo(weekly));
		Assert.That(singleCopy, Is.EqualTo(single));
		Assert.That(single, Is.Not.EqualTo(weekly));
	}

	private static void AssertInFolder(
		Outlook.AppointmentItem appointment, Outlook.MAPIFolder calendar)
	{
		Outlook.MAPIFolder parent =
			(Outlook.MAPIFolder)appointment.Parent;

		try
		{
			Assert.That(
				parent.StoreID,
				Is.EqualTo(calendar.StoreID),
				"The appointment is not in the temporary store.");
		}
		finally
		{
			Marshal.ReleaseComObject(parent);
		}
	}

	private static string CreateAndHash(
		OutlookTestContext context,
		Outlook.MAPIFolder calendar,
		Outlook.OlRecurrenceType? recurrenceType)
	{
		Outlook.Items items = calendar.Items;
		context.Track(items);

		Outlook.AppointmentItem appointment =
			(Outlook.AppointmentItem)items.Add(
				Outlook.OlItemType.olAppointmentItem);
		context.Track(appointment);

		// Stop before saving if Outlook chose another store.
		AssertInFolder(appointment, calendar);

		appointment.Subject = "Email.ToolKit recurrence test";
		appointment.Start = new DateTime(2001, 7, 2, 10, 0, 0);
		appointment.Duration = 30;
		appointment.ReminderSet = false;

		if (recurrenceType != null)
		{
			Outlook.RecurrencePattern pattern =
				appointment.GetRecurrencePattern();
			context.Track(pattern);
			pattern.RecurrenceType = recurrenceType.Value;
			pattern.Occurrences = 5;
		}

		appointment.Save();
		AssertInFolder(appointment, calendar);

		OutlookItem item = new(appointment);
		string? hash = item.Hash;
		Assert.That(hash, Is.Not.Null.And.Not.Empty);

		return hash!;
	}
}
