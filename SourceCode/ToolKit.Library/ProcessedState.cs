/////////////////////////////////////////////////////////////////////////////
// <copyright file="ProcessedState.cs" company="James John McGuire">
// Copyright © 2021 - 2026 James John McGuire. All Rights Reserved.
// </copyright>
/////////////////////////////////////////////////////////////////////////////

namespace ToolKit.Library;

/// <summary>
/// Specifies the result of processing.
/// </summary>
public enum ProcessedState
{
	/// <summary>
	/// Indicates that processing failed.
	/// </summary>
	Failed,

	/// <summary>
	/// Indicates that processing was skipped.
	/// </summary>
	Skipped,

	/// <summary>
	/// Indicates that processing succeeded.
	/// </summary>
	Succeeded,

	/// <summary>
	/// Indicates that the processing result is unknown.
	/// </summary>
	Unknown
}
