/////////////////////////////////////////////////////////////////////////////
// <copyright file="AppointmentRecurrenceTests.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit.Tests;

using System;
using NUnit.Framework;

/// <summary>
/// Checks the recurrence text used in appointment hashes.
/// </summary>
internal sealed class AppointmentRecurrenceTests
{
	private static readonly DateTime Start = new(2001, 7, 2, 10, 0, 0);

	/// <summary>Each pattern value must change the text.</summary>
	/// <param name="changed">The value that differs.</param>
	[TestCase("type")]
	[TestCase("interval")]
	[TestCase("dayOfWeekMask")]
	[TestCase("dayOfMonth")]
	[TestCase("monthOfYear")]
	[TestCase("instance")]
	[TestCase("patternStart")]
	[TestCase("patternEnd")]
	[TestCase("noEndDate")]
	[TestCase("occurrences")]
	[TestCase("startTime")]
	[TestCase("duration")]
	public void ChangedValueChangesText(string changed)
	{
		string original = Format(string.Empty);
		string other = Format(changed);
		Assert.That(other, Is.Not.EqualTo(original));
	}

	/// <summary>
	/// The placeholders of an endless series must not affect the text.
	/// </summary>
	[Test]
	public void EndlessSeriesIgnoresEndValues()
	{
		string first = OutlookAppointment.FormatRecurrence(
			1, 1, 2, 0, 0, 0, Start, Start, true, 1, Start, 30);
		string second = OutlookAppointment.FormatRecurrence(
			1, 1, 2, 0, 0, 0, Start, Start.AddYears(1), true, 9, Start, 30);
		Assert.That(second, Is.EqualTo(first));
	}

	private static string Format(string changed)
	{
		string text = OutlookAppointment.FormatRecurrence(
			changed == "type" ? 2 : 1,
			changed == "interval" ? 2 : 1,
			changed == "dayOfWeekMask" ? 4 : 2,
			changed == "dayOfMonth" ? 3 : 2,
			changed == "monthOfYear" ? 8 : 7,
			changed == "instance" ? 2 : 1,
			changed == "patternStart" ? Start.AddDays(1) : Start,
			changed == "patternEnd" ? Start.AddDays(29) : Start.AddDays(28),
			changed == "noEndDate",
			changed == "occurrences" ? 6 : 5,
			changed == "startTime" ? Start.AddHours(1) : Start,
			changed == "duration" ? 60 : 30);

		return text;
	}
}
