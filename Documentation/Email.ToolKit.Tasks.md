Clean Up build.cmd
Integrate Outlook 365
Process processed.txt list

# Email.ToolKit Tasks

This backlog contains unfinished work, not release commitments. Remove completed entries after recording significant changes in [release notes](ReleaseNotes.txt) and durable decisions in the existing reference documents. Routine validation logs do not need a permanent task record.

See [maintainer notes](DevelopmentNotes.md), [Outlook lifecycle](OutlookLifecycle.md), the [API audit](ApiCompatibilityAudit.md), and [duplicate comparison](Email.ToolKit.DuplicateComparison.md).

## Release tooling

- [ ] Keep automatic tagging consistent between `build.cmd release` and `build.cmd publish`. Verify an existing tag identifies the intended commit; never move a published tag. Ensure release notes are finalized before upload.
- [ ] Decide whether `build.cmd` needs a local-only Release build option; the current `release` command also uploads the executable.
- [ ] Evaluate removing `IncludeAllContentForSelfExtract` to resolve NETSDK1244. Validate the published executable's Outlook operations before changing extraction behavior.

## Confirmed defects

Reproduced by running the code, or observed on real data.

### Data loss and safety

- [ ] Compare changes to single occurrences of a recurring appointment. Series that differ only in a moved, edited or deleted occurrence still match.
- [ ] Stop folder-name patterns from merging distinct folders, such as `Invoices Dec` and `Invoices Feb`. The intended rules need to be decided first.
- [ ] Do not build attachment temporary paths from the sender's file name. Give each a unique path and delete it afterwards.
- [ ] Do not give all unsupported item types the same hash.
- [ ] Recognize deleted and reserved folders in non-English Outlook, and a root folder named `Inbox`.

### Incorrect results

- [ ] Hash attached `.msg` files stably. They serialize differently on each save, so affected messages never match.
- [ ] Keep the names of repeated headers during EML import.
- [ ] Sort headers independently of the current culture.
- [ ] Hash items that have no actions instead of skipping them.
- [ ] Report all folders from `list-total-duplicates`, not only the last one scanned.
- [ ] Keep commands from creating a PST file when its path is mistyped. `details`, `list-top-senders`, and `list-total-duplicates` only read, yet create it; so may the source path of `merge-folders`, `merge-stores`, `move-folder`, `remove-duplicates`, and `remove-empty-folders`. Creation stays valid for `add-pst` and migration or merge destinations. `export-eml`, `list-folders`, `list-ids`, and `delete` already reject missing PSTs.
- [ ] Correct the removed-duplicate count, which includes refused deletions, and all-store merge totals, which accumulate.
- [ ] Correct the boolean labels and enum values in `details` output.

### Crashes and performance

- [ ] Handle null and multi-value user properties, and locked attachment temporary files, without aborting the run.
- [ ] Handle empty or non-EML files during import without leaving a partial MSG or aborting the directory.
- [ ] Handle RTF bodies shorter than 10 bytes.
- [ ] Hash each item once during asynchronous duplicate removal.
- [ ] Make HTML body trimming linear; large runs of newlines take many seconds.

## Testing and maintainability

- [ ] Investigate why Outlook stops attaching PST files, mostly during test suite runs. Every later attach fails with "The Outlook data file (.pst) failed to load for this session" until Outlook is restarted. The cause is unknown.
- [ ] Separately on `main`, consider moving existing encoding and timeout readers into CommandsOptions and extracting shared integer/range validation. Preserve current command behavior and include the associated regression tests; keep this consolidation out of the experimental EML export work.
- [ ] Add focused `NormalizeFolderName` tests, including regex cases.
- [ ] Organize fixtures by subject (`CommandLine`, `Conversion`, `Outlook`, `Compatibility`), splitting `EmailToolKitTests` incrementally without changing setup/cleanup behavior. Review remaining `Test` prefixes; keep methods alphabetical and execution independent.
- [ ] Reuse cleanup helpers where useful without hiding test behavior. Identify real-Outlook fixtures consistently; keep ordinary integration tests in `test.cmd`, with `[Explicit]` reserved for individual manual scenarios.
- [ ] Review package architecture and transitive dependencies. Published 1.12.62/1.14.0 library DLLs target x64; the 1.14.1 candidate was managed AnyCPU, with consumer checks on 64-bit Windows. Verify actual 32-bit loading before promising support.
- [ ] **Important:** Provide a separate Outlook test profile or VM for integration tests, with a disposable default store, and make those tests refuse to run on other profiles. Only the live profile is available today: tests have saved drafts to its default store, repeated runs exhaust PST loading until Outlook restarts, and reading bodies or addresses can display security prompts. Document the setup under [Outlook verification](DevelopmentNotes.md#outlook-verification).
- [ ] Test runtime behavior without Outlook installed, separately from the COM-reference build requirement.
- [ ] Enable project-wide nullable checking incrementally, testing intended input contracts and preserving legacy public contracts in 1.x.
- [ ] Review exception-versus-failure-result conventions. Preserve established 1.x behavior unless changes are intentional and tested. Review store-operation wrappers together, including shared validation, exception reporting, exception-safe COM release, and attachment ownership/cleanup; avoid introducing a different policy only for `ExportEml`. The former mail-body export wrapper is saved locally in ignored `artifacts/GetMailBodies-wrapper.cs.txt` as a starting point. Preserve per-item export failure reporting separately from operation-level policy.
- [ ] Review the requested wider spacing after file-scoped namespaces separately from behavior changes.
- [ ] Review analyzer warnings and boolean-return documentation. Remove interim security references only when upstream dependencies retain the required fixes.
- [ ] Decide whether `delete` should attach an existing detached PST and whether deleting an item already in Deleted Items should require explicit force. Test attachment behavior and permanent deletion separately.
- [ ] Consolidate shared PST-file validation in a small library helper for application preflight and library callers. Review existing path handling and reuse `StorePath` for file identity; keep path, extension, and existence checks separate from connected Outlook-store lookup, folder operations, and attachment lifetime. Not all Outlook stores are PST-backed. Keep `OutlookStore` orchestration cohesive; introduce a separate PST-file object only if its responsibilities justify one. Review PST-path handling outside `OutlookSession` before introducing another normalization helper.
- [ ] Review command threading, async continuations, and connection lifetime in a separate sprint. Apply STA handling consistently across commands rather than adding command-specific worker threads.
- [ ] **Important:** Make import safe when moving into the destination fails. `OpenSharedItem` associates each MSG with the default store's Inbox, and the item is added there even when it is moved without an explicit save, so reordering alone does not avoid it. A failed `Move` can strand the message there. `AddMsgFile` returns null and logs the location, but `EmlToPst` and `DbxToPst` still report success; propagate the failure to their results and the command exit code. Add a regression test once a test profile exists. Avoiding the default Inbox entirely needs another creation method, such as Extended MAPI.
- [ ] Split `OutlookFolder.AddMsgFile` into three methods in better-suited classes: open the MSG (`OutlookSession`, reusing `OpenMailItemFile`), move the item into a folder and return the moved item (`OutlookFolder`), and mark it read and save it (`OutlookMail`). Retain `AddMsgFile` as a compatible wrapper in 1.x. Moving before marking read and saving preserved the sent state, times, attachment, and read state in a live check.
- [ ] Clarify delayed merge/move processing, folder paths, merge rules, command defaults, and version output for invalid-input versus explicit help.
- [ ] Extend appointment/contact hash inventories and MAPI mappings in the duplicate comparison reference. Test body normalization, read-state differences, and repeated-message send times before changing comparison rules.
- [ ] **Important:** Check the [possible gaps](Email.ToolKit.DuplicateComparison.md#not-compared) in duplicate comparison, starting with `Recipients` and `ReplyRecipients`: equal display names with different addresses can match unless the headers differ, so distinct messages could be deleted. Then check `RTFBody`, `InternetCodepage`, `FlagStatus`, `FlagIcon`, `FlagDueBy`, `Links`, and `PermissionTemplateGuid`. For each, reproduce a false match, then decide and record whether to compare it.
- [ ] Investigate duplicates that differ only in timestamps, some by about four minutes, and evaluate whether they can be processed safely. In a read-only sample, all six affected groups had an identical `SentOn` while `ReceivedTime` differed, from under a minute to over 15 minutes (but within about a day). Some copies shared a Message-ID and `Date` header, some had no Message-ID, and often only one copy had `Received` headers. One cause is confirmed: EML/DBX conversion through MsgKit ignores `Received` headers and writes the `Date` value as both the sent and delivery times, so an imported copy differs from a delivered one by the transit time. Fix that for new imports, and allow for copies already imported. Determine any other causes (transport, sender or PC clocks, delivery versus Sent copies, and time zones). Compare strong identity evidence with a plain time tolerance, report matches before any deletion, and keep genuinely repeated sends distinct.
- [ ] Extend the Outlook-to-MAPI mapping tests beyond the properties shared by posts and mail. Mail-only and received-only properties need a safe way to create test mail; bodies, binary streams, and voting options need Extended MAPI. Correct the comparison reference where results disagree, and leave mappings without meaningful test values marked unverified.
- [ ] Give `EmailToolKitTests` and `OutlookSessionIntegrationTests` the `Integration` category, so a category filter excludes live Outlook.
- [ ] A minimal .NET Framework 4.7.2 consumer of the package fails to load `System.Memory` without a binding redirect. Find the cause.
- [ ] Correct the malformed LinkedIn link in the README.

## Investigations needing reproduction

Record the version, input, Outlook state, reproduction steps, and expected result before treating these reports as confirmed defects.

- [ ] On `development`, fix partial-construction cleanup in `DuplicateTestData` and `OutlookTestContext`: constructor failures bypass caller `using` disposal, and store/root acquisition currently starts before the release guard. Preserve the original exception and still-attached backing files. Capture failing PST paths, HRESULTs, and attached-store state to investigate cumulative resource retention; GUID-unique filenames are already in use. Review COM ownership and reduce PST churn where isolation permits; retain independent creation/attachment tests. See [operational findings](DevelopmentNotes.md#outlookpst-resource-retention). This cleanup gap does not establish the initial `AddStore` failure cause; persistent locks are not evidence that a short pause will fix it. Investigate timing after apparently completed Outlook operations, especially bulk moves: prefer bounded observable-completion checks, and evaluate targeted test-only delays where needed rather than blanket sleeps.
- [ ] Recheck attaching to running Outlook across elevation levels, profiles, and installation/bitness combinations.
- [ ] Reproduce deletion failures involving particular item classes, special folders, and read-only calendars.
- [ ] Investigate attachment filename/save failures and temporary-file cleanup.
- [ ] Obtain sanitized historical EML samples to supplement synthetic attachment tests; verify real Outlook import and rendering.
- [ ] Recheck slash-containing folder names, relative PST paths, repeated/digit-suffixed names, and merges that appear to do nothing.
- [ ] Investigate mangled-message and missing-recipient reports using original DBX data.
- [ ] Improve merge/progress output with item/folder counts, skipped types, and cases with nothing to process.
- [ ] Reproduce remaining missing-method/test reports; distinguish stale assemblies from API changes using the historical audit.
- [ ] Review logging when a consuming application supplies no configuration.
- [ ] Found by reading the code: contact `Anniversary`, and appointment `ReminderMinutesBeforeStart` and time zones, are not hashed.
- [ ] Found by reading the code: `MergeStores` does not reject identical source and destination stores.
- [ ] Found by reading the code: `remove-duplicates` without a path processes every attached store, including OST and IMAP.
- [ ] Found by reading the code: six merge and move callers ignore the `SafeDelete` result, and several commands return zero after failures.
- [ ] Found by reading the code: `list-top-senders` may dereference a null store, and duplicate listing may treat non-mail items as mail.
- [ ] `remove-empty-folders` requires a path, so its all-stores branch is unreachable.
- [ ] Check whether the Serilog file sink still stops silently at its default size limit.

## Version 2 design candidates

These require design review; they do not authorize breaking changes in 1.x.

- [ ] Design a long-lived Outlook STA owner with COM dispatch, shutdown, reentrancy, timeout, and late-work rules. Stopping a wait does not cancel COM work.
- [ ] Reduce public COM exposure; consider an Outlook-specific library and review class names after deciding package boundaries.
- [ ] Redesign migration around explicit dependencies and possible non-PST destinations without forcing that redesign through the legacy static `Migrate` contract.
- [ ] Separate EML migration/copy helpers and folder/store/session responsibilities. Review directory enumeration and proposed public helpers individually.
- [ ] Consider a success result for `DbxDirectoryToPst` as an intentional major-version change; retain released void signatures in 1.x.
- [ ] Review obsolete wrappers, account-based constructors, singleton use, store-removal methods, and ID naming. Require usable migration paths before further deprecation/removal.
- [ ] Define profile selection and ownership/lifetime of returned Outlook objects.
- [ ] Reconcile the synchronous and asynchronous copies. The asynchronous ones move COM calls to pool threads, `Main` runs MTA, and `MoveAsync` never uses its cancellation token.
- [ ] Extract hash serialization from the COM reads so it can be tested without Outlook.

## Feature candidates and related projects

- [ ] Add consistent `PST::folder` argument concatenation across applicable commands, with shared application-side parsing and tests. Cover store display names that differ from PST filenames or root-folder names, duplicate store display names, and identical PST filenames in different directories. Verify unambiguous store selection without inferring filenames from display names. Preserve separate arguments and legacy folder-prefix behavior.
- [ ] Continue profile support exploration from branch `profile-info`; determine its release scope separately from the version 2 ownership design.
- [ ] Broaden contacts/calendar/report migration and duplicate detection.
- [ ] Add an option to normalize stored email bodies, such as transport-mangled line wrapping and quote prefixes in older replies and forwards. Keep this opt-in and separate from comparison-only normalization, which does not modify items; provide a preview and a way to recover the original before rewriting.
- [ ] Evaluate MBOX, Novell, MsMail, and EMC import requirements; some belong to other email projects.
- [ ] Consider configurable reserved folders, sender-based moves, attachment export, folder sorting, and Outlook rules.
- [ ] Evaluate UI, installer, add-in, configuration, and promotion work against demand. Justify native MAPI/performance work with measurements.
- [ ] Review DBX file/header validation, tree ordering/indexes, iteration, interim folders, and malformed-message coverage in DbxOutlookExpress; track implementation there.
- [ ] Revisit a client-validation callback in CommandLine.Commands. Move `--timeout` validation only after a tested replacement exists; check old command-line bug notes against specific reproductions. Reuse CommandsOptions validation with the parsed Command and unmodified positional values.
- [ ] Optionally submit the [MsgKit read-receipt issue draft](DevelopmentNotes.md#unsent-upstream-issue-draft). Retire the local adapter workaround only after a suitable upstream fix passes regression tests.
- [ ] Reproduce MSG-to-EML issues against the current MsgKit release with synthetic messages. File separate reports for HTML code-page decoding, dropped inline files and embedded messages, and missing SMTP addresses for Exchange recipients or senders. Discuss compressed RTF-to-HTML support upstream. Offer focused PRs with regression tests where the fix is clear.
- [ ] Add opt-in normalization for duplicate comparison only, with separate switches for bodies and import-added headers, and case-insensitive header names. Report matches and choose which copy to keep before removal uses it.
- [ ] Before merging `feature/get-mail-bodies`, document the experimental EML export fidelity limits and verify the final candidate on a disposable Outlook PST. Include an Outlook-saved Exchange message if available.

## Historical research

The adjacent Email repository retains the original `Email/Support/Email.ToolKit.Tasks.txt` snapshot and broader email/native-MAPI research. Unreviewed entries are not assumed resolved. The maintained duplicate comparison reference contains the curated property inventory and mappings; historical snippets do not specify current hash behavior.
