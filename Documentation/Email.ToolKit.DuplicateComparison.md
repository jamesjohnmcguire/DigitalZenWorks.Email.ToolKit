# Email.ToolKit Duplicate Comparison

This reference describes the current mail-hash inputs, including the serialization fix released in 1.14.1, and provides a MAPI-to-Outlook mapping for clients and the native MAPI work. It records implemented behavior rather than proposed comparison rules.

## What a hash represents

`OutlookItem.Hash` and `GetHashAsync` select properties through the relevant
mail, appointment, or contact wrapper. The selected buffers are concatenated
and hashed with SHA-256; the result is Base64 text. The usual path uses
`strict = false`. The instance property caches its first successful result;
create a fresh wrapper when examining changes to an item.

This compares selected Outlook data, not the original EML/MSG file bytes.
Matching visible subject/body text alone does not establish equal hashes.
Read state, reminders, categories, delivery times, custom properties, and
attachment metadata can also affect the result.

Hashes should not be treated as a permanent cross-version identifier or as
proof of C#/native equivalence. Property selection, encoding, normalization,
ordering, and serialization all matter. No algorithm/profile version is
currently embedded in the returned hash string.

Do not persist hashes. They are opaque values that can change between library versions, comparison options, runtimes, cultures, time zones, and Outlook configurations; recalculate before comparing.

## Current mail inputs

The source of truth is [OutlookMail.GetProperties][mail-source], together
with [OutlookItem's serializers][item-source]. This inventory follows the
binary hash path; the human-readable details output is not its byte format.

Buffers are appended in this order: actions, attachments, dates, enums,
strings, user properties, then a packed 16-bit boolean value. The common
combiner currently also allocates two additional trailing zero bytes.
These details matter when reproducing existing hashes in native code.

### Boolean bits, in order

```text
AlternateRecipientAllowed, AutoForwarded, AutoResolvedWinner,
DeleteAfterSubmit, IsMarkedAsTask, NoAging,
OriginatorDeliveryReportRequested, ReadReceiptRequested,
RecipientReassignmentProhibited, ReminderOverrideDefault,
ReminderPlaySound, ReminderSet, Saved, Sent, Submitted, UnRead
```

`UnRead` is included today. A read and an unread copy can therefore compare
differently. Changing that policy requires a separate reviewed behavior
change and regression tests.

### Dates, in order

```text
DeferredDeliveryTime, ExpiryTime, ReceivedTime, ReminderTime,
RetentionExpirationDate, SentOn, TaskCompletedDate, TaskDueDate,
TaskStartDate
```

Dates are serialized as concatenated round-trip (`O`) strings, then UTF-8.
They are not hashed as raw MAPI FILETIME structures. Some unavailable COM
properties have fallback values; see the implementation before porting.

### Enum values, in order

```text
BodyFormat, Class, Importance, MarkForDownload, Permission,
PermissionService, Sensitivity
```

The serializer writes integer values into a byte buffer. `Class` here is
Outlook's object-class enum; it is distinct from the `MessageClass` string.

### Strings, in order for the default hash

```text
BCC, BillingInformation, Body, Categories, CC, Companies,
ConversationTopic, FlagRequest, transport headers, HTMLBody,
MessageClass, Mileage, ReceivedByName, ReminderSoundFile,
ReplyRecipientNames, RetentionPolicyName, SenderEmailAddress,
SenderEmailType, SenderName, SentOnBehalfOfName, Subject, TaskSubject,
To, VotingOptions, VotingResponse
```

Each mail string is prefixed with its invariant decimal UTF-16 length (`string.Length`) and a colon, then the complete sequence is encoded as UTF-8. Null and empty strings both use `0:`. For example, `AB` / empty / `C` becomes `2:AB0:1:C`, while `A` / empty / `BC` becomes `1:A0:2:BC`. Length prefixes preserve boundaries even when values contain colons. Human-readable details output retains its existing format.

This replaces the unframed string concatenation used in 1.14.0 and earlier, which could assign the same hash to distinct field combinations. Mail hashes change with this fix; recalculate stored hashes before comparing them with hashes from the updated library. The selected properties and normalization rules are unchanged.

Mail recipients enter through the display strings `To`, `CC`, and `BCC`; this path does not serialize each row of the `Recipients` collection.

The default path omits `ConversationID`. Strict string extraction also adds
`ReceivedByEntryID`, `ReceivedOnBehalfOfEntryID`, and
`ReceivedOnBehalfOfName`; ordinary hash entry points do not request it.
`strict` does not automatically include every omitted Outlook property.

### Collections and normalization

- Actions include `CopyLike`, `Enabled`, `Name`, `Prefix`, `ReplyStyle`,
  `ResponseStyle`, and `ShowOn`, in collection order.
- Attachments include `DisplayName`, `Index`, `Position`, `Type`, available
  filename/path metadata, and Base64-encoded saved content. Collection order
  matters. The implementation uses temporary files; it is not a raw hash of
  the MAPI attachment table.
- User properties include `Formula`, `Name`, `Type`, `ValidationFormula`,
  `ValidationText`, and formatted `Value`, in collection order.
- In non-strict mode, `Body` uses `TrimEnd`, `HTMLBody` passes through
  `HtmlEmail.Trim`, and headers remove the matched MimeOLE version suffix,
  normalize `Errors-to:` to `Errors-To:`, and sort header lines.
- Header splitting/joining has target-framework conditional branches, and
  sorting uses the default string comparer. Do not assume hashes are proven
  identical across runtimes, cultures, or Outlook representations.

### Selected exclusions

`EntryID`, `CreationTime`, `LastModificationTime`, `ConversationIndex`,
`Size`, `DownloadState`, and `RTFBody` are not directly selected by the mail
hash path. Neither is the item's parent folder or store identity. These
omissions allow some storage-specific differences to be ignored, but they
are not a documented rationale for every historical exclusion.

Properties may also appear indirectly in included transport headers or user
properties; excluding a direct Outlook property is not a guarantee that all
related information has been removed from the comparison data.

The [complete list of exclusions](#not-compared) gives each one's MAPI counterpart.

## Mail property inventory and MAPI mapping

The canonical names below follow Microsoft's [MAPI name mapping][mapi-map].
The Outlook column identifies the related object-model view; correspondence
alone does not establish byte-for-byte equivalence.

This inventory covers all 98 properties of `MailItem`: 60 are used by the default hash, 3 more only by a strict comparison, and 35 are not compared. `PropertyAccessor` counts as used because the transport headers are read through it. Appointments and contacts are not covered yet.

### Reading the tables

- **Position:** where the value enters the hash. `B` is a bit number, `D` a date, `E` an enum and `S` a string, each counted in the orders given above.
- **MAPI identifier:** the `PR_` macro, or the `dispid` name for a named property. `PR_` string macros select their `_W` or `_A` variant according to the build.
- **ID:** the property ID, or the property set with the long ID (LID) or string name. Resolve named properties with `GetIDsFromNames` in each store, as their assigned IDs differ between stores.
- **Native, Direct:** one stored property, possibly needing type, time zone or default-value conversion.
- **Native, Derived:** Outlook computes or converts the value, so native code must reproduce that logic.
- **Native, Collection:** a table, stream or set of properties.
- **Native, None:** no stored counterpart is known.
- **Mapping, Documented:** Microsoft's Outlook reference names this MAPI property for this Outlook property.
- **Mapping, Tested:** the Outlook and raw values matched, using non-default values, on sampled mail or on a test post. Only the values and cases tried are proven.
- **Mapping, Unverified, likely:** matched by Microsoft's name and description of the MAPI property.
- **Mapping, Unverified, candidate:** related, but possibly incomplete or not what Outlook reads.
- **Mapping, Unverified:** no counterpart was found.

Names, types and IDs come from [MS-OXPROPS][ms-oxprops]. An asterisk marks a property absent from that specification, taken from the [MAPI canonical property reference][mapi-canonical] instead. A read-only check of 717 stored messages and a test post supplied the Tested grades. Matching defaults alone was not counted as evidence.

| Type | MAPI type | Code |
| --- | --- | --- |
| `PtypBinary` | `PT_BINARY` | `0x0102` |
| `PtypBoolean` | `PT_BOOLEAN` | `0x000B` |
| `PtypInteger32` | `PT_LONG` | `0x0003` |
| `PtypMultipleBinary` | `PT_MV_BINARY` | `0x1102` |
| `PtypMultipleString` | `PT_MV_UNICODE` | `0x101F` |
| `PtypObject` | `PT_OBJECT` | `0x000D` |
| `PtypString` | `PT_UNICODE` | `0x001F` |
| `PtypTime` | `PT_SYSTIME` | `0x0040` |

| Property set | GUID |
| --- | --- |
| `PS_PUBLIC_STRINGS` | `{00020329-0000-0000-C000-000000000046}` |
| `PSETID_Common` | `{00062008-0000-0000-C000-000000000046}` |
| `PSETID_Task` | `{00062003-0000-0000-C000-000000000046}` |
| `PS_INTERNET_HEADERS` | `{00020386-0000-0000-C000-000000000046}` |

### Compared by default

| Position | Outlook | MAPI property | MAPI identifier | Type | ID | Native | Mapping | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| B0 | `AlternateRecipientAllowed` | `PidTagAlternateRecipientAllowed` | `PR_ALTERNATE_RECIPIENT_ALLOWED` | `PtypBoolean` | `0x0002` | Direct | Unverified, likely | False if Outlook cannot read it. |
| B1 | `AutoForwarded` | `PidTagAutoForwarded` | `PR_AUTO_FORWARDED` | `PtypBoolean` | `0x0005` | Direct | Unverified, likely |  |
| B2 | `AutoResolvedWinner` | None found | - | - | - | None | Unverified | Outlook's conflict-resolution result. |
| B3 | `DeleteAfterSubmit` | `PidTagDeleteAfterSubmit` | `PR_DELETE_AFTER_SUBMIT` | `PtypBoolean` | `0x0E01` | Direct | Unverified, likely |  |
| B4 | `IsMarkedAsTask` | `PidTagToDoItemFlags`<br>`PidTagFlagStatus` | `PR_TODO_ITEM_FLAGS`<br>`PR_FLAG_STATUS` | `PtypInteger32`<br>`PtypInteger32` | `0x0E2B`<br>`0x1090` | Derived | Tested | Bit 0 of `PidTagToDoItemFlags` is set. |
| B5 | `NoAging` | `PidLidAgingDontAgeMe` | `dispidAgingDontAgeMe` | `PtypBoolean` | `PSETID_Common`, `0x850E` | Direct | Tested |  |
| B6 | `OriginatorDeliveryReportRequested` | `PidTagOriginatorDeliveryReportRequested` | `PR_ORIGINATOR_DELIVERY_REPORT_REQUESTED` | `PtypBoolean` | `0x0023` | Direct | Documented |  |
| B7 | `ReadReceiptRequested` | `PidTagReadReceiptRequested` | `PR_READ_RECEIPT_REQUESTED` | `PtypBoolean` | `0x0029` | Direct | Documented |  |
| B8 | `RecipientReassignmentProhibited` | `PidTagRecipientReassignmentProhibited` | `PR_RECIPIENT_REASSIGNMENT_PROHIBITED` | `PtypBoolean` | `0x002B` | Direct | Unverified, likely |  |
| B9 | `ReminderOverrideDefault` | `PidLidReminderOverride` | `dispidReminderOverride` | `PtypBoolean` | `PSETID_Common`, `0x851C` | Direct | Tested |  |
| B10 | `ReminderPlaySound` | `PidLidReminderPlaySound` | `dispidReminderPlaySound` | `PtypBoolean` | `PSETID_Common`, `0x851E` | Direct | Tested |  |
| B11 | `ReminderSet` | `PidLidReminderSet` | `dispidReminderSet` | `PtypBoolean` | `PSETID_Common`, `0x8503` | Direct | Tested |  |
| B12 | `Saved` | None found | - | - | - | None | Unverified | Whether the open item has unsaved changes. It is runtime state. |
| B13 | `Sent` | `PidTagMessageFlags` | `PR_MESSAGE_FLAGS` | `PtypInteger32` | `0x0E07` | Derived | Unverified, likely | `MSGFLAG_UNSENT` is clear. |
| B14 | `Submitted` | `PidTagMessageFlags` | `PR_MESSAGE_FLAGS` | `PtypInteger32` | `0x0E07` | Derived | Unverified, likely | `MSGFLAG_SUBMIT` is set. |
| B15 | `UnRead` | `PidTagMessageFlags` | `PR_MESSAGE_FLAGS` | `PtypInteger32` | `0x0E07` | Derived | Unverified, likely | `MSGFLAG_READ` is clear. Read and unread copies therefore differ. |
| D1 | `DeferredDeliveryTime` | `PidTagDeferredDeliveryTime` | `PR_DEFERRED_DELIVERY_TIME` | `PtypTime` | `0x000F` | Direct | Documented | `DateTime.MinValue` if Outlook cannot read it. |
| D2 | `ExpiryTime` | `PidTagExpiryTime` | `PR_EXPIRY_TIME` | `PtypTime` | `0x0015` | Direct | Tested |  |
| D3 | `ReceivedTime` | `PidTagMessageDeliveryTime` | `PR_MESSAGE_DELIVERY_TIME` | `PtypTime` | `0x0E06` | Direct | Tested |  |
| D4 | `ReminderTime` | `PidLidReminderTime` | `dispidReminderTime` | `PtypTime` | `PSETID_Common`, `0x8502` | Direct | Tested | Not the next signal time, `PidLidReminderSignalTime`. |
| D5 | `RetentionExpirationDate` | `PidTagRetentionDate`<br>`PidTagRetentionPeriod` | `PR_RETENTION_DATE`<br>`PR_RETENTION_PERIOD` | `PtypTime`<br>`PtypInteger32` | `0x301C`<br>`0x301A` | Derived | Unverified, candidate | Outlook calculates it in cached or offline mode. Exchange supplies it online. |
| D6 | `SentOn` | `PidTagClientSubmitTime` | `PR_CLIENT_SUBMIT_TIME` | `PtypTime` | `0x0039` | Direct | Documented |  |
| D7 | `TaskCompletedDate` | `PidLidTaskDateCompleted` | `dispidTaskDateCompleted` | `PtypTime` | `PSETID_Task`, `0x810F` | Direct | Tested |  |
| D8 | `TaskDueDate` | `PidLidTaskDueDate` | `dispidTaskDueDate` | `PtypTime` | `PSETID_Task`, `0x8105` | Direct | Tested | Stored as local time, usually midnight, not UTC. Do not convert it. |
| D9 | `TaskStartDate` | `PidLidTaskStartDate` | `dispidTaskStartDate` | `PtypTime` | `PSETID_Task`, `0x8104` | Direct | Tested | Stored as local time, usually midnight, not UTC. Do not convert it. |
| E1 | `BodyFormat` | `PidTagNativeBody`<br>`PidTagMessageEditorFormat`<br>`PidTagRtfInSync` | `PR_NATIVE_BODY_INFO`<br>`PR_MSG_EDITOR_FORMAT`<br>`PR_RTF_IN_SYNC` | `PtypInteger32`<br>`PtypInteger32`<br>`PtypBoolean` | `0x1016`<br>`0x5909`<br>`0x0E1F` | Derived | Unverified, candidate | Not a one-to-one mapping: items with a native body of 2 (RTF) were reported as plain text. Zero if Outlook cannot read it. |
| E2 | `Class` | `PidTagMessageClass` | `PR_MESSAGE_CLASS` | `PtypString` | `0x001A` | Derived | Unverified, candidate | The `OlObjectClass` value, always `olMail` (43) here. It is not the message class. |
| E3 | `Importance` | `PidTagImportance` | `PR_IMPORTANCE` | `PtypInteger32` | `0x0017` | Direct | Documented |  |
| E4 | `MarkForDownload` | `PidTagMessageStatus` | `PR_MSG_STATUS` | `PtypInteger32` | `0x0E17` | Derived | Unverified, candidate | Possibly `MSGSTATUS_REMOTE_DOWNLOAD` and `MSGSTATUS_REMOTE_DELETE`. |
| E5 | `Permission` | `PidNameRightsManagementLicense`<br>`PidNameContentClass` | None defined<br>None defined | `PtypMultipleBinary`<br>`PtypString` | `PS_PUBLIC_STRINGS`, `DRMLicense`<br>`PS_INTERNET_HEADERS`, `Content-Class` | Derived | Unverified, candidate | Information Rights Management state. Zero if Outlook cannot read it. |
| E6 | `PermissionService` | None found | - | - | - | None | Unverified | The permission service to use when sending. |
| E7 | `Sensitivity` | `PidTagSensitivity` | `PR_SENSITIVITY` | `PtypInteger32` | `0x0036` | Direct | Documented |  |
| S1 | `BCC` | `PidTagDisplayBcc` | `PR_DISPLAY_BCC` | `PtypString` | `0x0E02` | Direct | Tested | Display names only. |
| S2 | `BillingInformation` | `PidLidBilling` | `dispidBilling` | `PtypString` | `PSETID_Common`, `0x8535` | Direct | Tested | Empty if Outlook cannot read it. |
| S3 | `Body` | `PidTagBody` | `PR_BODY` | `PtypString` | `0x1000` | Derived | Unverified, likely | Outlook can synthesize it from HTML or RTF. Trailing whitespace is trimmed. |
| S4 | `Categories` | `PidNameKeywords` | None defined | `PtypMultipleString` | `PS_PUBLIC_STRINGS`, `Keywords` | Derived | Tested | Joined with the Windows list separator (`sList`) and a space. Some references call this `PidLidCategories`. Resolve it by the `Keywords` name. |
| S5 | `CC` | `PidTagDisplayCc` | `PR_DISPLAY_CC` | `PtypString` | `0x0E03` | Direct | Tested | Display names only. |
| S6 | `Companies` | `PidLidCompanies` | `dispidCompanies` | `PtypMultipleString` | `PSETID_Common`, `0x8539` | Derived | Tested | Joined with the Windows list separator and a space. |
| S7 | `ConversationTopic` | `PidTagConversationTopic` | `PR_CONVERSATION_TOPIC` | `PtypString` | `0x0070` | Direct | Tested |  |
| S8 | `FlagRequest` | `PidLidFlagRequest` | `dispidRequest` | `PtypString` | `PSETID_Common`, `0x8530` | Direct | Tested |  |
| S9 | `PropertyAccessor` (headers) | `PidTagTransportMessageHeaders` | `PR_TRANSPORT_MESSAGE_HEADERS` | `PtypString` | `0x007D` | Direct | Unverified, likely | Used only to read transport headers, which are normalized as described above. |
| S10 | `HTMLBody` | `PidTagHtml`<br>`PidTagBodyHtml`<br>`PidTagRtfCompressed` | `PR_HTML`<br>`PR_BODY_HTML`<br>`PR_RTF_COMPRESSED` | `PtypBinary`<br>`PtypString`<br>`PtypBinary` | `0x1013`<br>`0x1013`<br>`0x1009` | Derived | Unverified, likely | Outlook synthesizes HTML from plain text or RTF. `PidTagHtml` bytes use `PidTagInternetCodepage`. Trailing blank lines are trimmed. |
| S11 | `MessageClass` | `PidTagMessageClass` | `PR_MESSAGE_CLASS` | `PtypString` | `0x001A` | Direct | Documented |  |
| S12 | `Mileage` | `PidLidMileage` * | `dispidMileage` | `PtypString` | `PSETID_Common`, `0x8534` | Direct | Tested |  |
| S13 | `ReceivedByName` | `PidTagReceivedByName` | `PR_RECEIVED_BY_NAME` | `PtypString` | `0x0040` | Direct | Documented |  |
| S14 | `ReminderSoundFile` | `PidLidReminderFileParameter` | `dispidReminderFileParam` | `PtypString` | `PSETID_Common`, `0x851F` | Direct | Tested |  |
| S15 | `ReplyRecipientNames` | `PidTagReplyRecipientNames` | `PR_REPLY_RECIPIENT_NAMES` | `PtypString` | `0x0050` | Direct | Tested | Display names only. |
| S16 | `RetentionPolicyName` | `PidTagPolicyTag` | `PR_POLICY_TAG` | `PtypBinary` | `0x3019` | Derived | Unverified, candidate | The stored tag is an identifier. The name must be looked up. |
| S17 | `SenderEmailAddress` | `PidTagSenderEmailAddress` | `PR_SENDER_EMAIL_ADDRESS` | `PtypString` | `0x0C1F` | Direct | Documented | Not necessarily SMTP. See `SenderEmailType`. |
| S18 | `SenderEmailType` | `PidTagSenderAddressType` | `PR_SENDER_ADDRTYPE` | `PtypString` | `0x0C1E` | Direct | Unverified, likely |  |
| S19 | `SenderName` | `PidTagSenderName` | `PR_SENDER_NAME` | `PtypString` | `0x0C1A` | Direct | Documented |  |
| S20 | `SentOnBehalfOfName` | `PidTagSentRepresentingName` | `PR_SENT_REPRESENTING_NAME` | `PtypString` | `0x0042` | Direct | Documented |  |
| S21 | `Subject` | `PidTagSubject` | `PR_SUBJECT` | `PtypString` | `0x0037` | Direct | Documented | Stores can compose it from the subject prefix and normalized subject. |
| S22 | `TaskSubject` | `PidLidToDoTitle`<br>`PidTagSubject` | `dispidToDoTitle`<br>`PR_SUBJECT` | `PtypString`<br>`PtypString` | `PSETID_Common`, `0x85A4`<br>`0x0037` | Derived | Tested | Returns the subject when the item is not marked as a task. In those items `PidLidToDoTitle` was empty. |
| S23 | `To` | `PidTagDisplayTo` | `PR_DISPLAY_TO` | `PtypString` | `0x0E04` | Direct | Documented | Display names only. |
| S24 | `VotingOptions` | `PidLidVerbStream` | `dispidVerbStream` | `PtypBinary` | `PSETID_Common`, `0x8520` | Derived | Unverified, likely | Decoded from the verb stream and joined with the Windows list separator. |
| S25 | `VotingResponse` | `PidLidVerbResponse` | `dispidVerbResponse` | `PtypString` | `PSETID_Common`, `0x8524` | Direct | Unverified, likely |  |
| Actions | `Actions` | `PidLidVerbStream` | `dispidVerbStream` | `PtypBinary` | `PSETID_Common`, `0x8520` | Collection | Unverified, candidate | Selected fields of each action. See below. |
| Attachments | `Attachments` | `PidTagMessageAttachments` | `PR_MESSAGE_ATTACHMENTS` | `PtypObject` | `0x0E13` | Collection | Unverified, likely | Selected fields and the content of each attachment. See below. |
| User properties | `UserProperties` | `PidLidPropertyDefinitionStream` * | `dispidPropDefStream` | `PtypBinary` | `PSETID_Common`, `0x8540` | Collection | Unverified, candidate | Definitions are in the stream. Values are separate named properties. |

### Compared only when strict

A strict comparison adds these three strings. It also skips body, HTML and header normalization. `Hash` and `GetHashAsync` never use it.

| Position | Outlook | MAPI property | MAPI identifier | Type | ID | Native | Mapping | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| S26 | `ReceivedByEntryID` | `PidTagReceivedByEntryId` | `PR_RECEIVED_BY_ENTRYID` | `PtypBinary` | `0x003F` | Derived | Documented | Not hexadecimal. Outlook returns the raw bytes as UTF-16 code units, dropping an odd last byte. |
| S27 | `ReceivedOnBehalfOfEntryID` | `PidTagReceivedRepresentingEntryId` | `PR_RCVD_REPRESENTING_ENTRYID` | `PtypBinary` | `0x0043` | Derived | Documented | Not hexadecimal. Outlook returns the raw bytes as UTF-16 code units, dropping an odd last byte. |
| S28 | `ReceivedOnBehalfOfName` | `PidTagReceivedRepresentingName` | `PR_RCVD_REPRESENTING_NAME` | `PtypString` | `0x0044` | Direct | Documented |  |

### Not compared

The reason is an assessment of the current behavior, as the original reason for each omission was not recorded.

- **Runtime:** describes the running application rather than the message.
- **Store-specific:** can differ between otherwise identical copies.
- **Sending only:** controls how an item is sent.
- **Covered elsewhere:** the relevant information is already compared.
- **Possible gap:** messages differing only here are treated as duplicates, which might be wrong.
- **Not reviewed:** no clear reason to include or exclude it yet.

| Outlook | Reason | MAPI property | MAPI identifier | Type | ID | Native | Mapping | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `Application` | Runtime | None found | - | - | - | None | Unverified | The Outlook application object. |
| `Conflicts` | Store-specific | `PidTagConflictItems` * | `PR_CONFLICT_ITEMS` | Not stated | `0x1098` | Collection | Unverified, candidate | Synchronization conflict state. |
| `ConversationID` | Not reviewed | `PidTagConversationId` | `PR_CONVERSATION_ID` | `PtypBinary` | `0x3013` | Derived | Documented | Code to read it exists, but no hash path enables it, including strict. Shown as hexadecimal. |
| `ConversationIndex` | Not reviewed | `PidTagConversationIndex` | `PR_CONVERSATION_INDEX` | `PtypBinary` | `0x0071` | Direct | Documented | Binary, shown by Outlook as hexadecimal. |
| `CreationTime` | Store-specific | `PidTagCreationTime` | `PR_CREATION_TIME` | `PtypTime` | `0x3007` | Direct | Documented | Changes when a copy is created or imported. |
| `DownloadState` | Store-specific | `PidLidHeaderItem` * | `dispidHeaderItem` | `PtypInteger32` | `PSETID_Common`, `0x8578` | Derived | Unverified, candidate | Whether only the header has been downloaded. |
| `EnableSharedAttachments` | Sending only | None found | - | - | - | None | Unverified | Absent from Microsoft's current `MailItem` reference. |
| `EntryID` | Store-specific | `PidTagEntryId` | `PR_ENTRYID` | `PtypBinary` | `0x0FFF` | Direct | Documented | Identifies one copy in one store. Shown as hexadecimal. |
| `FlagDueBy` | Possible gap | `PidLidReminderTime` | `dispidReminderTime` | `PtypTime` | `PSETID_Common`, `0x8502` | Derived | Unverified, candidate | Absent from Microsoft's current `MailItem` reference. Overlaps the reminder and task dates. |
| `FlagIcon` | Possible gap | `PidTagFollowupIcon` | `PR_FOLLOWUP_ICON` | `PtypInteger32` | `0x1095` | Direct | Unverified, likely | Absent from Microsoft's current `MailItem` reference. Flag color is not otherwise compared. |
| `FlagStatus` | Possible gap | `PidTagFlagStatus` | `PR_FLAG_STATUS` | `PtypInteger32` | `0x1090` | Direct | Tested | Absent from Microsoft's current `MailItem` reference. Only partly reflected by `IsMarkedAsTask`. |
| `FormDescription` | Not reviewed | `PidLidFormStorage` *<br>`PidLidPageDirStream` * | `dispidFormStorage`<br>`dispidPageDirStream` | `PtypBinary`<br>`PtypBinary` | `PSETID_Common`, `0x850F`<br>`PSETID_Common`, `0x8513` | Derived | Unverified, candidate | Custom form definition. |
| `GetInspector` | Runtime | None found | - | - | - | None | Unverified | The window displaying the item. |
| `HasCoverSheet` | Sending only | None found | - | - | - | None | Unverified | Fax option, absent from Microsoft's current `MailItem` reference. |
| `InternetCodepage` | Possible gap | `PidTagInternetCodepage` | `PR_INTERNET_CPID` | `PtypInteger32` | `0x3FDE` | Direct | Tested | Differences appear only through the decoded body. |
| `IsConflict` | Runtime | `PidTagMessageStatus` | `PR_MSG_STATUS` | `PtypInteger32` | `0x0E17` | Derived | Unverified, candidate | Outlook says this depends on application state, such as being offline. |
| `IsIPFax` | Sending only | None found | - | - | - | None | Unverified | Fax option, absent from Microsoft's current `MailItem` reference. |
| `ItemProperties` | Covered elsewhere | None found | - | - | - | Collection | Unverified | A generic view of the other properties. |
| `LastModificationTime` | Store-specific | `PidTagLastModificationTime` | `PR_LAST_MODIFICATION_TIME` | `PtypTime` | `0x3008` | Direct | Documented | Changes when a copy is saved. |
| `Links` | Possible gap | `PidLidContactLinkEntry`<br>`PidLidContacts` | `dispidContactLinkEntry`<br>`dispidContacts` | `PtypBinary`<br>`PtypMultipleString` | `PSETID_Common`, `0x8585`<br>`PSETID_Common`, `0x853A` | Collection | Unverified, candidate | Linked contacts. |
| `MAPIOBJECT` | Runtime | None found | - | - | - | None | Unverified | The underlying MAPI object. |
| `OutlookInternalVersion` | Store-specific | `PidLidCurrentVersion` | `dispidCurrentVersion` | `PtypInteger32` | `PSETID_Common`, `0x8552` | Direct | Tested | The Outlook build that saved the item. |
| `OutlookVersion` | Store-specific | `PidLidCurrentVersionName` | `dispidCurrentVersionName` | `PtypString` | `PSETID_Common`, `0x8554` | Direct | Tested | The Outlook version that saved the item. |
| `Parent` | Store-specific | `PidTagParentEntryId` | `PR_PARENT_ENTRYID` | `PtypBinary` | `0x0E09` | Derived | Tested | The containing folder. |
| `PermissionTemplateGuid` | Possible gap | None found | - | - | - | None | Unverified | `Permission` does not distinguish templates. |
| `Recipients` | Possible gap | `PidTagMessageRecipients` | `PR_MESSAGE_RECIPIENTS` | `PtypObject` | `0x0E12` | Collection | Unverified, likely | Equal display names with different addresses are not distinguished, except through headers. |
| `RemoteStatus` | Not reviewed | `PidTagMessageStatus` | `PR_MSG_STATUS` | `PtypInteger32` | `0x0E17` | Derived | Unverified, candidate | Remote download state. Overlaps `MarkForDownload`. |
| `ReplyRecipients` | Possible gap | `PidTagReplyRecipientEntries` | `PR_REPLY_RECIPIENT_ENTRIES` | `PtypBinary` | `0x004F` | Collection | Unverified, likely | Only the display names are compared. |
| `RTFBody` | Possible gap | `PidTagRtfCompressed` | `PR_RTF_COMPRESSED` | `PtypBinary` | `0x1009` | Derived | Unverified, likely | RTF-only formatting differences are visible only if they reach `HTMLBody`. |
| `SaveSentMessageFolder` | Sending only | `PidTagSentMailEntryId` * | `PR_SENTMAIL_ENTRYID` | `PtypBinary` | `0x0E0A` | Derived | Unverified, likely | Where to save after sending. |
| `Sender` | Covered elsewhere | `PidTagSenderEntryId` | `PR_SENDER_ENTRYID` | `PtypBinary` | `0x0C19` | Derived | Unverified, likely | The sender's name, address and type are compared. |
| `SendUsingAccount` | Sending only | `PidLidInternetAccountName`<br>`PidLidInternetAccountStamp` | `dispidInetAcctName`<br>`dispidInetAcctStamp` | `PtypString`<br>`PtypString` | `PSETID_Common`, `0x8580`<br>`PSETID_Common`, `0x8581` | Derived | Unverified, candidate | The account used for sending. |
| `Session` | Runtime | None found | - | - | - | None | Unverified | The Outlook namespace object. |
| `Size` | Store-specific | `PidTagMessageSize` | `PR_MESSAGE_SIZE` | `PtypInteger32` | `0x0E08` | Direct | Tested | Storage size varies between copies. |
| `ToDoTaskOrdinal` | Not reviewed | `PidLidToDoOrdinalDate` | `dispidToDoOrdinalDate` | `PtypTime` | `PSETID_Common`, `0x85A0` | Direct | Tested | Sort order in the to-do list. Stored as local time, not UTC. |

### Attachment fields

Each attachment contributes the compared fields, in collection order and without length prefixes or separators. Other attachment members are not compared; the two most relevant are included below.

| Outlook | Status | MAPI property | MAPI identifier | Type | ID | Native | Mapping | Notes |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `DisplayName` | Compared | `PidTagDisplayName` | `PR_DISPLAY_NAME` | `PtypString` | `0x3001` | Direct | Tested | On the attachment, not the message. |
| `Index` | Compared | `PidTagAttachNumber` | `PR_ATTACH_NUM` | `PtypInteger32` | `0x0E21` | Derived | Tested | One more than `PidTagAttachNumber` in the mail sample. Gaps after deletion are untested. |
| `Position` | Compared | `PidTagRenderingPosition` | `PR_RENDERING_POSITION` | `PtypInteger32` | `0x370B` | Derived | Unverified, likely | Outlook returned 0 wherever MAPI held -1, meaning not rendered. |
| `Type` | Compared | `PidTagAttachMethod` | `PR_ATTACH_METHOD` | `PtypInteger32` | `0x3705` | Derived | Tested | The same numeric value as `OlAttachmentType`, for the types seen. |
| `FileName` | Compared | `PidTagAttachLongFilename`<br>`PidTagAttachFilename` | `PR_ATTACH_LONG_FILENAME`<br>`PR_ATTACH_FILENAME` | `PtypString`<br>`PtypString` | `0x3707`<br>`0x3704` | Derived | Tested | The long name matched; the short-name fallback is untested. Omitted from the metadata if Outlook cannot read it. |
| `PathName` | Compared | `PidTagAttachLongPathname`<br>`PidTagAttachPathname` | `PR_ATTACH_LONG_PATHNAME`<br>`PR_ATTACH_PATHNAME` | `PtypString`<br>`PtypString` | `0x370D`<br>`0x3708` | Derived | Unverified, likely | Omitted from the metadata if Outlook cannot read it. |
| Saved content | Compared | `PidTagAttachDataBinary`<br>`PidTagAttachDataObject` | `PR_ATTACH_DATA_BIN`<br>`PR_ATTACH_DATA_OBJ` | `PtypBinary`<br>`PtypObject` | `0x3701`<br>`0x3701` | Derived | Unverified, likely | The bytes written by `SaveAsFile`, as Base64. Embedded messages differ on each save. |
| Content ID | Not compared | `PidTagAttachContentId` | `PR_ATTACH_CONTENT_ID` | `PtypString` | `0x3712` | Direct | Unverified, likely | Read through `PropertyAccessor`. |
| `Size` | Not compared | `PidTagAttachSize` | `PR_ATTACH_SIZE` | `PtypInteger32` | `0x0E20` | Direct | Tested |  |

### Action and user-property fields

These fields have no individual MAPI property. They are encoded in the streams listed above, except user-property values, which are named properties.

| Collection | Compared, in order | Not compared |
| --- | --- | --- |
| `Actions` | `CopyLike`, `Enabled`, `Name`, `Prefix`, `ReplyStyle`, `ResponseStyle`, `ShowOn` | `MessageClass` |
| `UserProperties` | `Formula`, `Name`, `Type`, `ValidationFormula`, `ValidationText`, `Value` | Other members |

### Reproducing Outlook's values natively

- **Unreadable values:** only `AlternateRecipientAllowed`, `DeferredDeliveryTime`, `BodyFormat`, `Permission`, `BillingInformation` and attachment file and path metadata tolerate read errors. An error reading most other values leaves the item without a hash, so it is never matched. An item with no actions also gets no hash. A null or multivalued user property currently throws instead.
- **Absent values:** Outlook returns defaults for properties that are not stored. For `DeferredDeliveryTime`, `ExpiryTime`, `ReminderTime`, `RetentionExpirationDate`, `TaskCompletedDate`, `TaskDueDate`, `TaskStartDate` and `ToDoTaskOrdinal`, an unset date is returned as midnight on 1 January 4501.
- **Time:** MAPI times are normally UTC `FILETIME` values, which Outlook converts to local time. Where this was tested on stored mail, no ticks were lost. `TaskStartDate`, `TaskDueDate` and `ToDoTaskOrdinal` are exceptions: they are stored as local time and must not be converted. The hash uses the local values as text, so it depends on the time zone. `PropertyAccessor.UTCToLocalTime` rounds away seconds, so do not use it for parity.
- **Locale:** `Categories`, `Companies` and `VotingOptions` use the Windows list separator, and header sorting uses the current culture.
- **Runtime state:** `Saved` and `AutoResolvedWinner` have no known stored counterpart, and `Class` is constant for mail. Decide whether to remove them before requiring native and C# hashes to match.
- **Testing through Outlook:** `PropertyAccessor` refuses body, HTML and compressed RTF, and cannot return the verb or property-definition streams, so those mappings need Extended MAPI to test. Reading bodies, names or addresses through Outlook can display security prompts.
- **Large values:** [`GetProps`][getprops] can fail with `MAPI_E_NOT_ENOUGH_MEMORY` for strings and binary values of about 4 KB or more. Read those with `OpenProperty`, and never treat that error as an empty value.

### Interpreting the mapping

Microsoft documents [MessageClass][oom-messageclass] as corresponding to
PidTagMessageClass. Do not map it to [Class][oom-class], which returns an
OlObjectClass enum. This corrects an ambiguity in the old Properties notes.

Similarly, display-recipient strings do not replace a complete recipient
row mapping. The [To property][oom-to] describes display names; native
address resolution and recipient-table traversal need separate decisions.

For named properties, record the property-set GUID and numeric/string name,
plus data type. A store-assigned property ID alone is not a portable key;
see Microsoft's [named-property guidance][named-properties]. Expand the
mapping with those identities rather than guessing fixed tags for task,
reminder, category, contact, or appointment fields.

For each added mapping, record its item type, canonical and MAPI names,
property type/tag or named-property identity, object-model accessor,
inclusion rule, normalization, evidence, and any provider-specific caveats.
Unknown or unverified mappings should remain explicitly labelled.

## Appointment/contact and native follow-up

The dispatcher also supports appointment and contact wrappers, which have
their own selected properties. Appointments include a separate recipient
buffer; contacts and mail do not. As with mail, each contact and
appointment string property is prefixed with its length before hashing.
A recurring appointment also includes its pattern: type, interval, days,
month, instance, first and last dates, number of events, start time and
duration. Changes to single occurrences are not compared.
Their complete field-level inventories
and mappings remain follow-up work, not implied by the mail table above.

The local `mapi-library` branch contains a prototype in
`SourceCode/MapiLibrary/Message.cpp`, inspected at commit `8466d1b`.
It requests a different property list and its hash loop currently handles
string-valued properties while logging/skipping other returned types.
Its encoding/buffer construction and output representation need review
before comparing its hashes with C#. No native/C# parity is established.

Against the 60 properties compared by default, the prototype's 49 distinct tags cover the following.

- **Hashed as strings, when small enough for `GetProps` (13):** `BCC`, `Body`, `CC`, transport headers, `MessageClass`, `ReceivedByName`, `ReplyRecipientNames`, `SenderEmailAddress`, `SenderEmailType`, `SenderName`, `SentOnBehalfOfName`, `Subject`, `To`.
- **Requested, but skipped by the hash loop because of their type (8):** `Sent`, `Submitted`, `UnRead`, `ReceivedTime`, `SentOn`, `Importance`, `HTMLBody`, `Attachments`.
- **Principal property not requested, or mapping only a candidate (39):** `AlternateRecipientAllowed`, `AutoForwarded`, `AutoResolvedWinner`, `DeleteAfterSubmit`, `IsMarkedAsTask`, `NoAging`, `OriginatorDeliveryReportRequested`, `ReadReceiptRequested`, `RecipientReassignmentProhibited`, `ReminderOverrideDefault`, `ReminderPlaySound`, `ReminderSet`, `Saved`, `DeferredDeliveryTime`, `ExpiryTime`, `ReminderTime`, `RetentionExpirationDate`, `TaskCompletedDate`, `TaskDueDate`, `TaskStartDate`, `BodyFormat`, `Class`, `MarkForDownload`, `Permission`, `PermissionService`, `Sensitivity`, `BillingInformation`, `Categories`, `Companies`, `ConversationTopic`, `FlagRequest`, `Mileage`, `ReminderSoundFile`, `RetentionPolicyName`, `TaskSubject`, `VotingOptions`, `VotingResponse`, `Actions`, `UserProperties`.

It must not be used to delete duplicates in its current form:

- Values too large for `GetProps` arrive as `PT_ERROR` and are skipped. Messages differing only in a long body or header can therefore hash equally.
- `GetBytes` copies twice the UTF-8 string's length, reading beyond its buffer. Results can be unpredictable.
- Values have no length prefixes, so different field boundaries can hash equally.
- `PR_SUBJECT`, `PR_MESSAGE_DELIVERY_TIME` and `PR_SENT_REPRESENTING_NAME` are listed more than once.
- The array returned by `GetProps` is never released with `MAPIFreeBuffer`.

The original `MapiProperties.txt`, `Properties.txt`, and
`MapiCompareMessagesSnippets.txt` remain intact in the adjacent Email
repository's Support directory as research inputs. Their included/ignored
labels and comparison snippets are not automatically the current policy.

## Changing comparison rules

Before changing selection or normalization:

1. Record the existing and intended included/excluded properties, reason,
   affected item types, and version here.
2. Add cases that should compare equal and cases that must stay distinct,
   including attachments, read state, dates, recipient representations, and
   missing properties as relevant to the change.
3. Check property order, encoding, culture/time conversion, missing values,
   and delimiters as well as property identity. A shared property list alone
   cannot guarantee equal serialized data.
4. Update client release notes. If native and C# hashes must agree, establish
   shared fixtures and explicit serialization/profile rules first.

| Release | Documented policy change |
| --- | --- |
| 1.14.0 baseline | Initial source-derived mail inventory recorded; no hashing behavior changed by this documentation work. |
| 1.14.1 | Prefix mail string fields with invariant lengths to prevent field-boundary false positives. Mail hash values change; stored hashes require recalculation. |

Remaining work is tracked in [Email.ToolKit.Tasks.md](Email.ToolKit.Tasks.md).

[mail-source]: ../SourceCode/ToolKit.Library/OutlookMail.cs
[item-source]: ../SourceCode/ToolKit.Library/OutlookItem.cs
[mapi-canonical]: https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/mapi-canonical-properties
[ms-oxprops]: https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxprops/f6ab1613-aefe-447d-a49c-18217230b148
[getprops]: https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/imapiprop-getprops
[mapi-map]: https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/mapping-mapi-names-to-canonical-property-names
[oom-messageclass]: https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.outlook._mailitem.messageclass?view=outlook-pia
[oom-class]: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.class
[oom-to]: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.to
[named-properties]: https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/about-named-properties-used-by-outlook
