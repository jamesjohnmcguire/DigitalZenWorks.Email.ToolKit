/////////////////////////////////////////////////////////////////////////////
// <copyright file="OutlookMapiMappingTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using NUnit.Framework;
using Outlook = Microsoft.Office.Interop.Outlook;

/// <summary>
/// Compares Outlook values with their raw MAPI properties.
/// </summary>
/// <remarks>
/// Uses a post, which is saved in its own folder. A new mail item can be
/// saved to the Drafts of the default store instead. Only properties shared
/// by posts and mail are covered, and none that Outlook's security guard
/// protects, such as bodies, names and addresses, as reading those can
/// display a prompt.
/// </remarks>
[Apartment(ApartmentState.STA)]
[Category("Integration")]
[NonParallelizable]
internal sealed class OutlookMapiMappingTests
{
	private const string Common = "http://schemas.microsoft.com/mapi/id/" +
		"{00062008-0000-0000-C000-000000000046}/";

	private const string PropertyTag =
		"http://schemas.microsoft.com/mapi/proptag/";

	private const string PublicStrings =
		"http://schemas.microsoft.com/mapi/string/" +
		"{00020329-0000-0000-C000-000000000046}/";

	private const string Task = "http://schemas.microsoft.com/mapi/id/" +
		"{00062003-0000-0000-C000-000000000046}/";

	/// <summary>
	/// Values set through Outlook must be found in the documented properties.
	/// </summary>
	/// <remarks>Every value differs from its default, as equal defaults
	/// would not show that the mapping is right.</remarks>
	[Test]
	public void SharedPropertiesMatchMapiValues()
	{
		using OutlookTestContext context = new();
		Outlook.PostItem post = CreatePost(context);

		using (Assert.EnterMultipleScope())
		{
			SetValues(post);

			Outlook.PropertyAccessor accessor = post.PropertyAccessor;
			context.Track(accessor);

			CheckSimpleValues(post, accessor);
			CheckListValues(post, accessor);
			CheckTimes(post, accessor);
		}
	}

	private static void Check(
		string name,
		Func<object?> readOutlook,
		Func<object?> readMapi,
		object? unwanted)
	{
		string outlook = Read(readOutlook);
		string mapi = Read(readMapi);
		string defaultValue = Read(() => unwanted);

		Assert.That(
			outlook,
			Is.Not.EqualTo(defaultValue),
			name + " was not set");
		Assert.That(mapi, Is.EqualTo(outlook), name);
	}

	private static void CheckListValues(
		Outlook.PostItem post, Outlook.PropertyAccessor accessor)
	{
		Check(
			"Categories",
			() => post.Categories,
			() => Join(accessor.GetProperty(
				PublicStrings + "Keywords/0000101F")),
			string.Empty);

		Check(
			"Companies",
			() => post.Companies,
			() => Join(accessor.GetProperty(Common + "8539101F")),
			string.Empty);
	}

	private static void CheckSimpleValues(
		Outlook.PostItem post, Outlook.PropertyAccessor accessor)
	{
		Check(
			"BillingInformation",
			() => post.BillingInformation,
			() => accessor.GetProperty(Common + "8535001F"),
			string.Empty);

		Check(
			"Importance",
			() => (int)post.Importance,
			() => accessor.GetProperty(PropertyTag + "0x00170003"),
			(int)Outlook.OlImportance.olImportanceNormal);

		Check(
			"IsMarkedAsTask",
			() => post.IsMarkedAsTask,
			() => ((int)accessor.GetProperty(
				PropertyTag + "0x0E2B0003") & 1) != 0,
			false);

		Check(
			"Mileage",
			() => post.Mileage,
			() => accessor.GetProperty(Common + "8534001F"),
			string.Empty);

		Check(
			"NoAging",
			() => post.NoAging,
			() => accessor.GetProperty(Common + "850E000B"),
			false);

		Check(
			"ReminderOverrideDefault",
			() => post.ReminderOverrideDefault,
			() => accessor.GetProperty(Common + "851C000B"),
			false);

		Check(
			"ReminderPlaySound",
			() => post.ReminderPlaySound,
			() => accessor.GetProperty(Common + "851E000B"),
			false);

		Check(
			"ReminderSet",
			() => post.ReminderSet,
			() => accessor.GetProperty(Common + "8503000B"),
			false);

		Check(
			"ReminderSoundFile",
			() => post.ReminderSoundFile,
			() => accessor.GetProperty(Common + "851F001F"),
			string.Empty);

		Check(
			"Sensitivity",
			() => (int)post.Sensitivity,
			() => accessor.GetProperty(PropertyTag + "0x00360003"),
			(int)Outlook.OlSensitivity.olNormal);

		Check(
			"TaskSubject",
			() => post.TaskSubject,
			() => accessor.GetProperty(Common + "85A4001F"),
			"Mapping test");
	}

	private static void CheckTimes(
		Outlook.PostItem post, Outlook.PropertyAccessor accessor)
	{
		DateTime none = new(4501, 1, 1);

		Check(
			"ExpiryTime",
			() => post.ExpiryTime,
			() => ToLocal(accessor.GetProperty(PropertyTag + "0x00150040")),
			none);

		Check(
			"ReminderTime",
			() => post.ReminderTime,
			() => ToLocal(accessor.GetProperty(Common + "85020040")),
			none);

		// These three are stored as local time, unlike other MAPI times.
		Check(
			"TaskStartDate",
			() => post.TaskStartDate,
			() => accessor.GetProperty(Task + "81040040"),
			none);

		Check(
			"TaskDueDate",
			() => post.TaskDueDate,
			() => accessor.GetProperty(Task + "81050040"),
			none);

		Check(
			"ToDoTaskOrdinal",
			() => post.ToDoTaskOrdinal,
			() => accessor.GetProperty(Common + "85A00040"),
			none);
	}

	private static Outlook.PostItem CreatePost(OutlookTestContext context)
	{
		OutlookSession session = new(context.NameSpace);

		string path = context.StorePath("mapping.pst");
		Outlook.Store store = session.GetStore(path)!;
		context.Track(store);

		Outlook.MAPIFolder root = store.GetRootFolder();
		context.Track(root);

		Outlook.Folders folders = root.Folders;
		context.Track(folders);

		Outlook.MAPIFolder folder = folders.Add("Mappings");
		context.Track(folder);

		Outlook.Items items = folder.Items;
		context.Track(items);

		Outlook.PostItem post = (Outlook.PostItem)items.Add(
			Outlook.OlItemType.olPostItem);
		context.Track(post);

		post.Subject = "Mapping test";
		post.Save();

		Outlook.MAPIFolder parent = (Outlook.MAPIFolder)post.Parent;
		context.Track(parent);

		// Outside the multiple scope, so this stops before any further write.
		Assert.That(
			parent.EntryID,
			Is.EqualTo(folder.EntryID),
			"Never write to an item outside the test-owned store.");

		return post;
	}

	private static string Join(object? values)
	{
		List<string> parts = new();

		if (values is string single)
		{
			parts.Add(single);
		}
		else if (values is IEnumerable sequence)
		{
			foreach (object value in sequence)
			{
				string part = Convert.ToString(
					value, CultureInfo.InvariantCulture) ?? string.Empty;
				parts.Add(part);
			}
		}

		string separator = CultureInfo.CurrentCulture.TextInfo.ListSeparator;
		string result = string.Join(separator + " ", parts);

		return result;
	}

	private static string Read(Func<object?> read)
	{
		string result;

		try
		{
			object? value = read();

			if (value is DateTime time)
			{
				result = time.ToString(
					"yyyy-MM-dd HH:mm:ss.fffffff",
					CultureInfo.InvariantCulture);
			}
			else
			{
				result = Convert.ToString(
					value, CultureInfo.InvariantCulture) ?? string.Empty;
			}
		}
		catch (Exception exception) when
			(exception is COMException ||
			exception is InvalidCastException)
		{
			result = "Unreadable: " + exception.Message;
		}

		return result;
	}

	private static void SetValues(Outlook.PostItem post)
	{
		string separator =
			CultureInfo.CurrentCulture.TextInfo.ListSeparator + " ";

		// Marking as a task first, as it resets reminder and task values.
		Try("MarkAsTask", () =>
			post.MarkAsTask(Outlook.OlMarkInterval.olMarkNoDate));

		Try("TaskStartDate", () =>
			post.TaskStartDate = LocalTime(2099, 3, 2, 0, 0));
		Try("TaskDueDate", () =>
			post.TaskDueDate = LocalTime(2099, 3, 4, 0, 0));
		Try("TaskSubject", () => post.TaskSubject = "Mapping task");
		Try("ToDoTaskOrdinal", () =>
			post.ToDoTaskOrdinal = LocalTime(2099, 3, 3, 9, 30));

		Try("BillingInformation", () => post.BillingInformation = "Billing");
		Try("Categories", () =>
			post.Categories = "Mapping A" + separator + "Mapping B");
		Try("Companies", () =>
			post.Companies = "Company A" + separator + "Company B");
		Try("ExpiryTime", () =>
			post.ExpiryTime = LocalTime(2099, 5, 6, 9, 30));
		Try("Importance", () =>
			post.Importance = Outlook.OlImportance.olImportanceHigh);
		Try("Mileage", () => post.Mileage = "42");
		Try("NoAging", () => post.NoAging = true);
		Try("Sensitivity", () =>
			post.Sensitivity = Outlook.OlSensitivity.olConfidential);

		// Far in the future, so that no reminder is displayed.
		Try("ReminderSet", () => post.ReminderSet = true);
		Try("ReminderTime", () =>
			post.ReminderTime = LocalTime(2099, 7, 8, 9, 30));
		Try("ReminderOverrideDefault", () =>
			post.ReminderOverrideDefault = true);
		Try("ReminderPlaySound", () => post.ReminderPlaySound = true);
		Try("ReminderSoundFile", () =>
			post.ReminderSoundFile = "mapping-test.wav");

		Try("Save", () => post.Save());
	}

	private static DateTime LocalTime(
		int year, int month, int day, int hour, int minute)
	{
		DateTime result =
			new(year, month, day, hour, minute, 0, DateTimeKind.Local);

		return result;
	}

	private static DateTime ToLocal(object value)
	{
		DateTime utc = DateTime.SpecifyKind((DateTime)value, DateTimeKind.Utc);

		// PropertyAccessor.UTCToLocalTime loses seconds, so is not used.
		DateTime local =
			TimeZoneInfo.ConvertTimeFromUtc(utc, TimeZoneInfo.Local);

		return local;
	}

	private static void Try(string name, Action action)
	{
		Assert.That(() => action(), Throws.Nothing, "Setting " + name);
	}
}
