# Outlook and Email Processing Deep Dive

## 1. Classic Outlook connection

[`Connect-Outlook`](../src/outlook/outlookConnector.ps1#L2) creates
`Outlook.Application` through COM, calls `GetNamespace("MAPI")`, then
`GetDefaultFolder(6)` to obtain the default Inbox. It returns an object with
`Outlook`, `Namespace`, and `Inbox` references. The connector catches
connection errors and throws a generic `IOException`; it does not expose
mailbox content in the error.

The integration therefore depends on the installed **Classic Outlook** client,
its configured profile, Windows COM registration, and an interactive session.
Microsoft Graph is not used.

## 2. Outlook items and identity fields

| Property | Meaning in this project |
|---|---|
| `Class` | Outlook item class. The reader accepts class `43` as a MailItem. |
| `EntryID` | Outlook's identifier for an item in a store. |
| `StoreID` | Identifies the Outlook store containing the item; used with EntryID as a fallback. |
| `InternetMessageId` | Message-level Internet identifier read through MAPI property tag `0x1035001F`; preferred when available. |
| `ReceivedTime` | Message-received timestamp; used for requested time windows and dashboard eligibility. |
| `Subject`, `SenderName`, `SenderEmailAddress` | Metadata used in matching/reporting. Sender address is not included in the General Dashboard. |
| `Body`, `BodyFormat` | Content fields accessed only after eligibility checks in the general batch flow. |

## 3. Metadata-first batching

In [src/email/emailReader.ps1](../src/email/emailReader.ps1#L1),
`New-OutlookEmailBatchContext` obtains `Inbox.Items`, sorts by
`[ReceivedTime]`, snapshots the current count, and tries to read the Inbox
`StoreID`. `Get-OutlookEmailBatch` uses an offset and a batch size, so
`-Limit` controls each batch, not the total number of items.

When called with `-MetadataOnly`, the reader:

1. Reads item class and skips non-MailItem values.
2. Tries to read the Internet Message ID; if unavailable, the later identity
   path can use `StoreID + EntryID`.
3. Reads EntryID, sender metadata, subject, and received time.
4. Leaves Body and BodyFormat empty and holds the original COM object in
   `OutlookItem`.

The main workflow then checks time bounds, duplicate state, and configured
source/rule applicability before calling `Get-OutlookEmailBody`. A failed
metadata property is counted; later safe items can continue. Outlook does not
offer a transactionally frozen collection, so mailbox mutations during the
scan can still affect item positions.

## 4. Canonical identifier and fingerprint

[`Get-EmailProcessingIdentifier`](../src/engine/deduplication.ps1#L115)
chooses:

```text
InternetMessageId:<trimmed value>
```

when InternetMessageId is available, otherwise:

```text
StoreID:<trimmed value>|EntryID:<trimmed value>
```

The fallback requires both values. If neither canonical form is available,
the code throws rather than silently registering an unstable identifier.
`Get-EmailIdentifierFingerprint` computes SHA-256 over the UTF-8 bytes of the
canonical identifier and returns uppercase hexadecimal. Processed-state
membership compares the canonical identifier; a fingerprint is used for
selected-email validation, review references, and safe comparisons.

An Internet Message ID is a message-level identifier generally carried in the
mail headers. EntryID is store-specific; a moved/copied item can receive a
different EntryID, which is why the stable Internet Message ID is preferred.

## 5. Body access and deferred getters

`Get-OutlookEmailBody` in
[src/email/emailReader.ps1](../src/email/emailReader.ps1#L351) supports two
shapes:

- A synthetic object that already has a `Body` property.
- An Outlook metadata adapter with an `OutlookItem`; it calls a
  `DeferredBodyGetter` when present, otherwise reads the COM item's Body
  property, reads BodyFormat, and removes the Outlook item reference from the
  metadata proxy.

In the ordinary batch flow, body access happens after metadata eligibility
checks. In persistent single-item processing,
[`New-PersistentSelectedEmailAdapter`](../src/engine/persistentSingleEmail.ps1#L521)
adds a deferred body getter. It captures the selected COM item, its StoreID,
the exact expected fingerprint, and a shared diagnostic-stage hashtable. Just
before `$sourceItem.Body`, it calls `Assert-PersistentEmailFingerprint`.
That function reconstructs the metadata fingerprint and throws on missing or
mismatched identity. Only after a match does the getter access the body.

This closure design deliberately holds the live Outlook item reference for
later access. The getter is evaluated in the same process and selected adapter
lifetime; errors are wrapped by `Get-OutlookEmailBody` with the underlying
exception as `InnerException` and a safe stage label. It does not record body
text in diagnostics.

### Persistent re-evaluation guard

`Invoke-PersistentSingleEmailProcessing` requires a 64-hex fingerprint and,
when `-Reevaluate` is specified, a non-empty reason. It verifies the selected
item before creating the adapter and again after acquiring the process lock.
The common monitoring cycle then verifies the target again immediately before
the deferred body read. Re-evaluation is permitted only for an already
processed email and generates an audit record. It does not rewrite processed
state.

## 6. Source matching and safe reads

The monitor reads metadata before body. It does not body-read:

- Out-of-window items when the scan has a ReceivedTime range.
- Already processed duplicates, except for the exact explicit re-evaluation
  target.
- Emails that do not match an enabled configured source/rule.
- Non-MailItem Outlook objects.

The separate MuleSoft recent-candidate reader uses its own recent scan and
requires the subject to begin with `[TEST]` immediately before it adds the
candidate for body evaluation. This is a MuleSoft workflow safety gate, not a
universal exemption from source configuration. The evaluator itself does not
connect to Outlook; the reader supplies selected email content.

## 7. Outlook read-only boundary

The integrated `src/main.ps1` entry point explicitly rejects
`-ApplyFlagging`. It uses Inbox collection, item property access, and local
file writes; the integrated flow does not send, delete, move, reply to, or
mark Outlook items read. `flagEmail.ps1` can perform a flag mutation if a
caller explicitly invokes `Set-OutlookEmailFlag -Apply`; that path is not
permitted through the integrated main entry point. Treat that function as a
separate capability and do not use it for this POC.

## 8. Failure cases

| Failure | Current handling |
|---|---|
| Outlook connection unavailable | `Connect-Outlook` throws a generic error; continuous monitoring catches recoverable cycle failures, clears its connection reference, and retries on a later interval. |
| Inbox snapshot failure | Reader wraps it as an IO error; the cycle cannot safely claim a full scan. |
| Individual metadata property failure | In metadata-only batch mode, records an error type/index and continues to other items where safe. |
| Invalid/missing ReceivedTime in a bounded scan | The item is skipped before body access and counted as a processing/window error. |
| Body property failure | `Get-OutlookEmailBody` throws a wrapped IO error with a safe stage and inner exception; the cycle increments processing errors and does not mark the item processed. |
| Persistent fingerprint mismatch | Body getter throws before reading the body. The caller receives a processing error; it is not converted into a successful read. |
| Fingerprint cannot be reconstructed | The single-email validator fails closed; it does not fall back to reading the body. |

## 9. Distinguish discovery from validation

`discoverMuleSoftEmails.ps1` is metadata-only candidate discovery and emits a
fingerprint. It does not mean the body was read or the email was classified.
The separate isolated validator resolves one exact target, applies the
`[TEST]` guard, protects production-path state with scratch/exclusivity
checks, and validates only that selected message. Persistent general
single-email processing is another distinct entry point. Do not equate any
preview output with a persisted dashboard failure.

## 10. References

- [src/outlook/outlookConnector.ps1](../src/outlook/outlookConnector.ps1)
- [src/email/emailReader.ps1](../src/email/emailReader.ps1)
- [src/engine/deduplication.ps1](../src/engine/deduplication.ps1)
- [src/engine/persistentSingleEmail.ps1](../src/engine/persistentSingleEmail.ps1)
- [scripts/runSingleEmailValidation.ps1](../scripts/runSingleEmailValidation.ps1)
- [scripts/processSingleEmailPersistently.ps1](../scripts/processSingleEmailPersistently.ps1)
- [scripts/discoverMuleSoftEmails.ps1](../scripts/discoverMuleSoftEmails.ps1)
- [scripts/validateMuleSoftInbox.ps1](../scripts/validateMuleSoftInbox.ps1)
