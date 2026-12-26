/////////////////////////////////////////////////////////////////////////////
// <copyright file="ExchangeSupport.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using MimeKit;

/// <summary>
/// Identifies Exchange directory addresses and checks SMTP alternatives.
/// </summary>
internal static class ExchangeSupport
{
	/// <summary>
	/// Identifies an Exchange address from its type or directory address.
	/// </summary>
	/// <param name="addressType">The recorded address type.</param>
	/// <param name="address">The recorded address.</param>
	/// <returns>True if the address is an Exchange address.</returns>
	internal static bool IsExchangeAddress(string addressType, string address)
	{
		bool isExchangeAddress = addressType.Equals(
			"EX", StringComparison.OrdinalIgnoreCase) ||
			address.StartsWith("/O=", StringComparison.OrdinalIgnoreCase) ||
			address.StartsWith("EX:/O=", StringComparison.OrdinalIgnoreCase);

		return isExchangeAddress;
	}

	/// <summary>
	/// Checks whether a value is a bare SMTP mailbox address with a domain.
	/// </summary>
	/// <param name="address">The address to check.</param>
	/// <returns>True if the value contains a usable SMTP mailbox.</returns>
	internal static bool IsSmtpAddress(string address)
	{
		bool result = false;
		bool parseResult =
			MailboxAddress.TryParse(address, out MailboxAddress? mailbox);

		if (parseResult == true && mailbox != null &&
			!string.IsNullOrEmpty(mailbox.Domain) &&
			string.Equals(mailbox.Address, address, StringComparison.Ordinal))
		{
			result = true;
		}

		return result;
	}
}
