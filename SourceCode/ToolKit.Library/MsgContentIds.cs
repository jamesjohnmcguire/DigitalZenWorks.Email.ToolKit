/////////////////////////////////////////////////////////////////////////////
// <copyright file="MsgContentIds.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using MimeKit;
using OpenMcdf;

/// <summary>
/// Keeps files with content IDs when an MSG file has no stored HTML.
/// </summary>
/// <remarks>MsgKit drops such files, because it treats them as linked to an
/// HTML body it does not have. It keeps files without content IDs, so the IDs
/// are removed from a conversion copy and restored in the converted message.
/// </remarks>
internal sealed class MsgContentIds
{
	private const string AttachmentPrefix = "__attach_version1.0_";
	private const string ContentIdPrefix = "__substg1.0_3712";
	private const string DataStreamName = "__substg1.0_37010102";
	private const string HtmlStreamName = "__substg1.0_10130102";
	private const string UnicodeSuffix = "001F";

	private readonly List<KeyValuePair<string, byte[]>> files = [];

	/// <summary>
	/// Gets a value indicating whether any content IDs were removed.
	/// </summary>
	internal bool HasRemovedIds => files.Count > 0;

	/// <summary>
	/// Removes content IDs from a copy of an MSG file without stored HTML.
	/// </summary>
	/// <param name="msgFile">The readable, seekable MSG stream. Neither its
	/// content nor its position is changed.</param>
	/// <returns>The copy to convert, which the caller must dispose.</returns>
	/// <exception cref="NotSupportedException">A file with a content ID has no
	/// readable data.</exception>
	internal MemoryStream CreateConversionCopy(Stream msgFile)
	{
		long position = msgFile.Position;
		MemoryStream copy = new();
		msgFile.CopyTo(copy);
		msgFile.Position = position;
		copy.Position = 0;

		using (RootStorage root =
			RootStorage.Open(copy, StorageModeFlags.LeaveOpen))
		{
			EntryInfo[] entries = root.EnumerateEntries().ToArray();
			bool hasHtml =
				entries.Any(entry => entry.Name == HtmlStreamName);

			foreach (EntryInfo entry in entries)
			{
				if (hasHtml == false && entry.Name.StartsWith(
					AttachmentPrefix, StringComparison.Ordinal) == true)
				{
					RemoveContentId(root.OpenStorage(entry.Name));
				}
			}
		}

		copy.Position = 0;

		return copy;
	}

	/// <summary>
	/// Puts the removed content IDs back on their files. Files the HTML body
	/// refers to are grouped with it, so they display inline.
	/// </summary>
	/// <param name="message">The converted message.</param>
	/// <exception cref="NotSupportedException">A file is missing from the
	/// converted message.</exception>
	internal void Restore(MimeMessage message)
	{
		List<MimePart> parts = message.BodyParts.OfType<MimePart>().ToList();
		List<MimePart> restored = [];

		foreach (KeyValuePair<string, byte[]> file in files)
		{
			MimePart? part = parts.FirstOrDefault(candidate =>
				HasData(candidate, file.Value) == true);

			if (part == null)
			{
				throw new NotSupportedException(
					"A file with content ID " + file.Key +
					" would be lost.");
			}

			part.ContentId = file.Key;
			parts.Remove(part);
			restored.Add(part);
		}

		RelateToHtml(message, restored);
	}

	private static bool HasData(MimePart part, byte[] data)
	{
		bool result = false;

		if (part.Content != null)
		{
			using MemoryStream decoded = new();
			part.Content.DecodeTo(decoded);
			byte[] actual = decoded.ToArray();
			byte[] expected = data;

			// The conversion may rewrite the line endings of text files.
			if (part.ContentType.IsMimeType("text", "*") == true)
			{
				actual = RemoveCarriageReturns(actual);
				expected = RemoveCarriageReturns(expected);
			}

			result = actual.SequenceEqual(expected);
		}

		return result;
	}

	private static Multipart? FindParent(MimeEntity? entity, MimeEntity child)
	{
		Multipart? parent = null;

		if (entity is Multipart multipart)
		{
			if (multipart.Contains(child) == true)
			{
				parent = multipart;
			}
			else
			{
				parent = multipart.
					Select(item => FindParent(item, child)).
					FirstOrDefault(found => found != null);
			}
		}

		return parent;
	}

	private static bool IsReferenced(string html, string? contentId)
	{
		string reference = "cid:" + contentId;

#if NET5_0_OR_GREATER
		bool result = html.Contains(reference, StringComparison.Ordinal);
#else
		bool result = html.Contains(reference);
#endif

		return result;
	}

	private static byte[]? ReadStream(Storage storage, string name)
	{
		byte[]? data = null;

		if (storage.TryOpenStream(name, out CfbStream? stream) == true)
		{
			using (stream)
			using (MemoryStream copy = new())
			{
				stream.CopyTo(copy);
				data = copy.ToArray();
			}
		}

		return data;
	}

	private static void RelateToHtml(
		MimeMessage message, List<MimePart> restored)
	{
		TextPart? html = message.BodyParts.OfType<TextPart>().
			FirstOrDefault(part =>
				part.IsHtml == true && part.IsAttachment == false);

		if (html != null)
		{
			string text = html.Text;
			List<MimePart> linked = restored.Where(part =>
				IsReferenced(text, part.ContentId) == true).ToList();

			if (linked.Count > 0)
			{
				MultipartRelated related = [];

				foreach (MimePart part in linked)
				{
					FindParent(message.Body, part)?.Remove(part);
					part.ContentDisposition ??= new ContentDisposition();
					part.ContentDisposition.Disposition =
						ContentDisposition.Inline;
				}

				Multipart? parent = FindParent(message.Body, html);

				if (parent == null)
				{
					message.Body = related;
				}
				else
				{
					parent[parent.IndexOf(html)] = related;
				}

				related.Add(html);
				linked.ForEach(related.Add);
			}
		}
	}

	private static byte[] RemoveCarriageReturns(byte[] data)
	{
		return data.Where(value => value != (byte)'\r').ToArray();
	}

	private void RemoveContentId(Storage attachment)
	{
		string[] names = attachment.EnumerateEntries().
			Select(entry => entry.Name).
			Where(name => name.StartsWith(
				ContentIdPrefix, StringComparison.Ordinal) == true).
			ToArray();

		foreach (string name in names)
		{
			Encoding encoding = Encoding.Default;

			if (name.EndsWith(UnicodeSuffix, StringComparison.Ordinal) == true)
			{
				encoding = Encoding.Unicode;
			}

			byte[] value = ReadStream(attachment, name) ?? [];
			string contentId = encoding.GetString(value).TrimEnd('\0');

			if (contentId.Length > 0)
			{
				byte[]? data = ReadStream(attachment, DataStreamName);

				if (data == null)
				{
					throw new NotSupportedException(
						"The file with content ID " + contentId +
						" cannot be read.");
				}

				files.Add(new KeyValuePair<string, byte[]>(contentId, data));
				attachment.Delete(name);
			}
		}
	}
}
