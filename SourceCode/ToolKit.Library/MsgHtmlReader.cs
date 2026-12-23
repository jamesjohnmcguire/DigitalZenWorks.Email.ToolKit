/////////////////////////////////////////////////////////////////////////////
// <copyright file="MsgHtmlReader.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

#nullable enable

namespace DigitalZenWorks.Email.ToolKit;

using System;
using System.IO;
using System.Text;
using OpenMcdf;

/// <summary>
/// Reads the HTML stored in an MSG file using the message's code page.
/// </summary>
/// <remarks>Outlook does not always save raw HTML. Items it has imported or
/// edited can hold only RTF, leaving nothing here to read.</remarks>
internal static class MsgHtmlReader
{
	private const int EntryLength = 16;
	private const int HeaderLength = 32;
	private const string HtmlStreamName = "__substg1.0_10130102";
	private const uint InternetCodePageTag = 0x3FDE0003;
	private const string PropertiesStreamName = "__properties_version1.0";
	private const int Utf8CodePage = 65001;

	/// <summary>
	/// Gets the stored HTML when it is in a code page other than UTF-8.
	/// </summary>
	/// <param name="msgFile">The readable, seekable MSG stream. Its position
	/// is preserved.</param>
	/// <returns>The decoded HTML, or null when the message has no stored
	/// HTML, records no code page, or uses UTF-8.</returns>
	/// <exception cref="ArgumentException">The code page is unknown.
	/// </exception>
	/// <exception cref="NotSupportedException">The code page is not
	/// supported.</exception>
	internal static string? ReadNonUtf8Html(Stream msgFile)
	{
		string? html = null;
		long position = msgFile.Position;

		using (RootStorage root =
			RootStorage.Open(msgFile, StorageModeFlags.LeaveOpen))
		{
			int codePage = ReadCodePage(root);

			if (codePage != 0 && codePage != Utf8CodePage &&
				root.TryOpenStream(HtmlStreamName, out CfbStream? stream) ==
				true)
			{
				using (stream)
				{
					html = Decode(stream, codePage);
				}
			}
		}

		msgFile.Position = position;

		return html;
	}

	private static string Decode(Stream stream, int codePage)
	{
		// The provider covers code pages that .NET does not include.
		Encoding encoding =
			CodePagesEncodingProvider.Instance.GetEncoding(codePage) ??
			Encoding.GetEncoding(codePage);
		using StreamReader reader = new(stream, encoding);
		string text = reader.ReadToEnd();

		return text.TrimEnd('\0');
	}

	private static int ReadCodePage(RootStorage root)
	{
		int codePage = 0;

		if (root.TryOpenStream(
			PropertiesStreamName, out CfbStream? stream) == true)
		{
			using (stream)
			using (MemoryStream copy = new())
			{
				stream.CopyTo(copy);
				byte[] properties = copy.ToArray();

				for (int offset = HeaderLength;
					offset + EntryLength <= properties.Length;
					offset += EntryLength)
				{
					uint tag = BitConverter.ToUInt32(properties, offset);

					if (tag == InternetCodePageTag)
					{
						codePage =
							BitConverter.ToInt32(properties, offset + 8);
						break;
					}
				}
			}
		}

		return codePage;
	}
}
