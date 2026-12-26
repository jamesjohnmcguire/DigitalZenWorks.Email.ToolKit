/////////////////////////////////////////////////////////////////////////////
// <copyright file="MsgExchangeAddresses.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using System.IO;
using System.Text;
using MimeKit;
using OpenMcdf;

/// <summary>
/// Supplies MsgKit with SMTP addresses for Exchange entries on an MSG copy.
/// </summary>
internal static class MsgExchangeAddresses
{
	private const string RecipientAddressTag = "3003001F";
	private const string RecipientAddressTypeTag = "3002001F";
	private const string RecipientPrefix = "__recip_version1.0_#";
	private const string SenderAddressTag = "0C1F001F";
	private const string SenderAddressTypeTag = "0C1E001F";
	private const string SenderSmtpTag = "5D01001F";
	private const string SmtpTag = "39FE001F";
	private const string StreamPrefix = "__substg1.0_";

	/// <summary>
	/// Prepares the sender and recipients before MsgKit can omit an address.
	/// </summary>
	/// <param name="msgCopy">The writable Unicode MSG conversion copy.</param>
	/// <exception cref="NotSupportedException">An Exchange address has no
	/// usable SMTP address.</exception>
	internal static void Normalize(Stream msgCopy)
	{
		long position = msgCopy.Position;

		try
		{
			using RootStorage root =
				RootStorage.Open(msgCopy, StorageModeFlags.LeaveOpen);

			NormalizeAddress(
				root,
				SenderAddressTypeTag,
				SenderAddressTag,
				SenderSmtpTag,
				"sender");

			foreach (EntryInfo entry in root.EnumerateEntries())
			{
				if (entry.Name.StartsWith(
					RecipientPrefix, StringComparison.Ordinal) == true)
				{
					Storage recipient = root.OpenStorage(entry.Name);
					NormalizeAddress(
						recipient,
						RecipientAddressTypeTag,
						RecipientAddressTag,
						null,
						"recipient");
				}
			}
		}
		finally
		{
			msgCopy.Position = position;
		}
	}

	private static bool IsExchangeAddress(string addressType, string address)
	{
		bool isExchangeAddress = addressType.Equals(
			"EX", StringComparison.OrdinalIgnoreCase) ||
			address.StartsWith("/O=", StringComparison.OrdinalIgnoreCase) ||
			address.StartsWith("EX:/O=", StringComparison.OrdinalIgnoreCase);

		return isExchangeAddress;
	}

	private static bool IsSmtpAddress(string address)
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

	private static void NormalizeAddress(
		Storage storage,
		string addressTypeTag,
		string emailTag,
		string? senderSmtpTag,
		string role)
	{
		string addressType = ReadString(storage, addressTypeTag);
		string address = ReadString(storage, emailTag);

		bool isExchange = IsExchangeAddress(addressType, address);

		if (isExchange == true)
		{
			string smtp = ReadString(storage, SmtpTag);
			bool isSmtpAddress = IsSmtpAddress(smtp);

			if (isSmtpAddress == false)
			{
				if (senderSmtpTag != null)
				{
					smtp = ReadString(storage, senderSmtpTag);
				}

				isSmtpAddress = IsSmtpAddress(smtp);

				if (isSmtpAddress == false)
				{
					smtp = address;
				}

				isSmtpAddress = IsSmtpAddress(smtp);

				if (isSmtpAddress == false)
				{
					string message =
						"The Exchange " + role + " has no usable SMTP address.";
					throw new NotSupportedException(message);
				}

				// MsgKit reads PR_SMTP_ADDRESS for both sender and recipients.
				WriteSmtpAddress(storage, smtp);
			}
		}
	}

	private static string ReadString(Storage storage, string propertyTag)
	{
		string value = string.Empty;
		CfbStream? stream = null;

		try
		{
			bool result = storage.TryOpenStream(
				StreamPrefix + propertyTag, out stream);

			if (result == true && stream != null)
			{
				using StreamReader reader = new(stream, Encoding.Unicode);
				value = reader.ReadToEnd();
				value = value.TrimEnd('\0');
				value = value.Trim();
			}
		}
		finally
		{
			stream?.Dispose();
			stream = null;
		}

		return value;
	}

	private static void WriteSmtpAddress(Storage storage, string address)
	{
		string name = StreamPrefix + SmtpTag;

		CfbStream? existing = null;
		bool result = storage.TryOpenStream(name, out existing);

		if (result == true && existing != null)
		{
			storage.Delete(name);
		}

		existing?.Dispose();

		byte[] bytes = Encoding.Unicode.GetBytes(address);
		using CfbStream stream = storage.CreateStream(name);
		stream.Write(bytes, 0, bytes.Length);
	}
}
