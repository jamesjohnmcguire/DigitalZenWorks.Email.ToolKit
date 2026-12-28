/////////////////////////////////////////////////////////////////////////////
// <copyright file="EmlConverter.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using System.IO;
using System.Linq;
using System.Text;
using MimeKit;
using MsgKit;
using OpenMcdf;

/// <summary>
/// Converts between EML and MSG while preserving selected message content.
/// </summary>
internal static class EmlConverter
{
	private const string AttachmentPrefix = "__attach_version1.0_";
	private const string ObjectStorageName = "__substg1.0_3701000D";
	private const string PropertiesStreamName = "__properties_version1.0";

	/// <summary>
	/// Converts a source EML file without modifying its archived contents.
	/// </summary>
	/// <param name="emlFileName">The source EML file.</param>
	/// <param name="msgFileName">The new MSG file to create.</param>
	internal static void ConvertEmlToMsg(
		string emlFileName, string msgFileName)
	{
		using FileStream input = new(
			emlFileName, FileMode.Open, FileAccess.Read);
		using FileStream output = new(
			msgFileName, FileMode.CreateNew, FileAccess.Write);

		ConvertEmlToMsg(input, output);
	}

	/// <summary>
	/// Converts EML data, preserving read receipts as ordinary attachments.
	/// Messages without notifications are passed to MsgKit unchanged.
	/// </summary>
	/// <param name="emlFile">The readable, seekable EML input stream.</param>
	/// <param name="msgFile">The writable, seekable MSG output stream.</param>
	internal static void ConvertEmlToMsg(Stream emlFile, Stream msgFile)
	{
		long inputPosition = emlFile.Position;
		byte[]? conversionCopy = CreateConversionCopy(emlFile);

		if (conversionCopy == null)
		{
			emlFile.Position = inputPosition;
			Converter.ConvertEmlToMsg(emlFile, msgFile);
		}
		else
		{
			using MemoryStream normalized = new(conversionCopy, false);
			Converter.ConvertEmlToMsg(normalized, msgFile);
		}
	}

	/// <summary>
	/// Converts MSG to EML, decoding stored HTML by its code page and using
	/// fallback HTML when the converted message has no HTML body.
	/// </summary>
	/// <param name="msgFile">The readable, seekable MSG input stream.</param>
	/// <param name="emlFile">The writable EML output stream.</param>
	/// <param name="fallbackHtml">HTML to use if missing.</param>
	/// <exception cref="NotSupportedException">The message has an attached
	/// message or an Exchange address without a usable SMTP address.
	/// </exception>
	internal static void ConvertMsgToEml(
		Stream msgFile, Stream emlFile, string? fallbackHtml = null)
	{
		if (HasEmbeddedMessage(msgFile) == true)
		{
			throw new NotSupportedException(
				"Messages with attached messages cannot be exported yet.");
		}

		// MsgKit decodes stored HTML as UTF-8, whatever its code page.
		string? storedHtml = MsgHtmlReader.ReadNonUtf8Html(msgFile);

		// MsgKit also drops files with content IDs when no HTML is stored.
		MsgContentIds contentIds = new();
		using MemoryStream input = contentIds.CreateConversionCopy(msgFile);
		MsgExchangeAddresses.Normalize(input);

		bool isEmpty = string.IsNullOrEmpty(fallbackHtml);

		if (storedHtml == null && isEmpty == true &&
			contentIds.HasRemovedIds == false)
		{
			// Write directly when the MIME output needs no inspection
			// or repair.
			Converter.ConvertMsgToEml(input, emlFile);
		}
		else
		{
			// Buffer the conversion so MimeKit can inspect and repair the MIME.
			using MemoryStream converted = new();
			Converter.ConvertMsgToEml(input, converted);
			converted.Position = 0;

			using MimeMessage message = MimeMessage.Load(converted);
			bool changed = false;

			if (storedHtml != null)
			{
				// Correct the HTML text that MsgKit decoded as UTF-8.
				changed = ReplaceHtmlBody(message, storedHtml);
			}

			if (changed == false &&
				string.IsNullOrEmpty(message.HtmlBody) == true)
			{
				// Prefer decoded MSG HTML when adding a missing body part.
				string? html = storedHtml ?? fallbackHtml;

				if (string.IsNullOrEmpty(html) == false)
				{
					AddHtmlBody(message, html!);
					changed = true;
				}
			}

			if (contentIds.HasRemovedIds == true)
			{
				// Restore IDs after the HTML is ready so inline files can link.
				contentIds.Restore(message);
				changed = true;
			}

			if (changed == true)
			{
				message.WriteTo(emlFile);
			}
			else
			{
				// Keep MsgKit's original bytes when no repair was needed.
				converted.Position = 0;
				converted.CopyTo(emlFile);
			}
		}
	}

	private static void AddHtmlBody(MimeMessage message, string html)
	{
		TextPart? htmlPart = null;

		try
		{
			htmlPart = new TextPart("html");
			htmlPart.Text = html;

			if (message.Body is Multipart mixed &&
				mixed.ContentType.IsMimeType("multipart", "mixed") == true)
			{
				// Keep attachments in the outer MIME container.
				if (mixed.Count > 0 && mixed[0] is TextPart mixedText &&
					mixedText.IsPlain == true &&
					mixedText.IsAttachment == false)
				{
					mixed[0] = new MultipartAlternative { mixedText, htmlPart };
				}
				else
				{
					mixed.Insert(0, htmlPart);
				}

				htmlPart = null;
			}
			else if (message.Body is TextPart text &&
				text.IsPlain == true &&
				text.IsAttachment == false)
			{
				message.Body = new MultipartAlternative { text, htmlPart };
				htmlPart = null;
			}
			else if (message.Body == null)
			{
				message.Body = htmlPart;
				htmlPart = null;
			}
			else
			{
				// A lone attachment or other part stays beside the new body.
				message.Body =
					new Multipart("mixed") { htmlPart, message.Body };
				htmlPart = null;
			}
		}
		finally
		{
			// The MIME message owns the part once it is added to the tree.
			htmlPart?.Dispose();
		}
	}

	/// <summary>
	/// Serializes a conversion copy only when a notification needs repair.
	/// Disposes the parsed message before MsgKit parses the selected input.
	/// </summary>
	/// <param name="emlFile">The source MIME stream to inspect.</param>
	/// <returns>Normalized EML bytes, or null when no repair is needed.
	/// </returns>
	private static byte[]? CreateConversionCopy(Stream emlFile)
	{
		byte[]? data = null;

		using MimeMessage message = MimeMessage.Load(emlFile);
		bool normalized = NormalizeReadReceipts(message);

		if (normalized != false)
		{
			using MemoryStream copy = new();
			message.WriteTo(copy);

			data = copy.ToArray();
		}

		return data;
	}

	/// <summary>
	/// Stores the notification body as a normal attachment so MsgKit cannot
	/// discard it in its specialized notification conversion branch.
	/// </summary>
	/// <param name="notification">The parsed notification to preserve.</param>
	/// <returns>An attachment that owns its serialized notification data.
	/// </returns>
	private static MimePart CreateReadReceiptAttachment(
		MessageDispositionNotification notification)
	{
		using MemoryStream serialized = new();
		notification.WriteTo(FormatOptions.Default, serialized, true);

		byte[] fields = serialized.ToArray();
		string? fileName = notification.FileName;

		if (string.IsNullOrWhiteSpace(fileName))
		{
			fileName = "read-receipt.txt";
		}

		MimePart attachment = new("application", "octet-stream");
		attachment.ContentDisposition =
			new ContentDisposition(ContentDisposition.Attachment);
		attachment.FileName = fileName;
		attachment.ContentId = notification.ContentId;
		attachment.ContentLocation = notification.ContentLocation;
		attachment.ContentDescription = notification.ContentDescription;
		attachment.ContentTransferEncoding = ContentEncoding.Base64;

		MemoryStream content = new(fields, false);
		attachment.Content = new MimeContent(content);

		return attachment;
	}

	// MsgKit leaves attached messages out without reporting it.
	private static bool HasEmbeddedMessage(Stream msgFile)
	{
		bool found = false;
		long position = msgFile.Position;

		using (RootStorage root =
			RootStorage.Open(msgFile, StorageModeFlags.LeaveOpen))
		{
			foreach (EntryInfo entry in root.EnumerateEntries())
			{
				if (entry.Name.StartsWith(
					AttachmentPrefix, StringComparison.Ordinal) == true)
				{
					Storage attachment = root.OpenStorage(entry.Name);

					// An attached message is stored as a nested storage with
					// its own properties, unlike an OLE object.
					bool tryOpenStorage = attachment.TryOpenStorage(
						ObjectStorageName, out Storage? content);

					if (content != null)
					{
						bool tryOpenStream = content.TryOpenStream(
							PropertiesStreamName, out CfbStream? properties);

						if (properties != null)
						{
							properties.Dispose();
						}

						if (tryOpenStorage == true && tryOpenStream == true)
						{
							found = true;
							break;
						}
					}
				}
			}
		}

		msgFile.Position = position;

		return found;
	}

	/// <summary>
	/// Replaces notifications in the MIME body of the conversion copy.
	/// </summary>
	/// <param name="message">The parsed source message.</param>
	/// <returns>True when at least one notification was replaced.</returns>
	private static bool NormalizeReadReceipts(MimeMessage message)
	{
		bool normalized = false;

		if (message.Body is MessageDispositionNotification notification)
		{
			MimePart attachment = CreateReadReceiptAttachment(notification);
			message.Body = attachment;
			notification.Dispose();
			normalized = true;
		}
		else if (message.Body is Multipart multipart)
		{
			normalized = NormalizeReadReceipts(multipart);
		}

		return normalized;
	}

	/// <summary>
	/// Replaces notification parts while retaining attached messages intact.
	/// MsgKit saves attached messages as EML rather than converting their body.
	/// </summary>
	/// <param name="multipart">The multipart body to examine.</param>
	/// <returns>True when at least one notification was replaced.</returns>
	private static bool NormalizeReadReceipts(Multipart multipart)
	{
		bool normalized = false;

		for (int index = 0; index < multipart.Count; index++)
		{
			MimeEntity part = multipart[index];

			if (part is MessageDispositionNotification notification)
			{
				MimePart attachment = CreateReadReceiptAttachment(notification);

				multipart[index] = attachment;
				notification.Dispose();
				normalized = true;
			}
			else if (part is Multipart nested)
			{
				bool nestedChanged = NormalizeReadReceipts(nested);

				if (nestedChanged == true)
				{
					normalized = true;
				}
			}
		}

		return normalized;
	}

	private static bool ReplaceHtmlBody(MimeMessage message, string html)
	{
		TextPart? htmlPart = message.BodyParts.OfType<TextPart>().
			FirstOrDefault(part =>
				part.IsHtml == true && part.IsAttachment == false);

		if (htmlPart != null)
		{
			htmlPart.SetText(Encoding.UTF8, html);
			htmlPart.ContentTransferEncoding = ContentEncoding.QuotedPrintable;
		}

		return htmlPart != null;
	}
}
