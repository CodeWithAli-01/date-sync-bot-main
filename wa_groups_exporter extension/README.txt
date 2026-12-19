WA GROUP EXPORTER - 11.6.1

UPDATE
Reload the existing unpacked extension at chrome://extensions, then click Sync groups.
If automatic reconnection fails, refresh WhatsApp Web and try again.
Updating the same installation preserves saved groups, dates and employee details.

PHOTO EXPORTS (DEFAULT)
Select groups and dates, then Download Excel. No photo-review import needed.
WhatsApp can store an SD parent and a separate HD replacement upload for one visible
photo. Native pairedMediaType HD_IMAGE_CHILD identifies the replacement. It is excluded;
SD_IMAGE_PARENT, ordinary images and album images remain. Files are marked PHOTOS.
This applies to all selected groups/date ranges, without employee/date-specific rules.
Native metadata from the supplied Kiran capture independently matched all nine observed
photo IDs: seven SD parents plus two ordinary images; six HD children excluded.
This counts photo messages, not visual content: it does not classify faces or clinic visits.

OPTIONAL REVIEW AND RAW ARCHIVE
Manual photo review can select specific observed message IDs for one exact group/day.
An imported review remains strict: missing/new IDs or wrong scope cause an error.
Legacy cached pages without native classifier data retain the previous reviewed-only
fallback. Reload extension AND refresh WhatsApp to activate the new protocol path.
About your exports contains an unchecked Raw archive option. It retains all unique image
records, including HD children, and marks filenames RAW-UNVERIFIED. It is not persisted.
Clear an old imported review to return to automatic photo counting.

PRIVACY AND ACCURACY
No messages sent, no data uploaded, no automatic scrolling. Exact IDs deduplicate repeated
captures. Resolution, download state, invis, time proximity and media hashes never decide
which messages to merge or exclude. Missing/conflicting classifier output blocks automatic
export. Older history is best-effort; incomplete history is marked INCOMPLETE.
LID identifiers are not phone numbers. Profiles apply only to matching actual sender phones.
WhatsApp internal APIs may change; native field semantics verified on supplied capture.

DEVELOPMENT
Tests and console diagnostic scripts are not loaded by the extension. Runtime release ZIP
contains only manifest, popup, bridge, content, worker and their required local helpers.
Run from repository root:
node --test "wa_groups_exporter extension/tests/exporter.test.mjs" "wa_groups_exporter extension/tests/reviewed-export.test.mjs" "wa_groups_exporter extension/tests/review-runtime.test.mjs" "wa_groups_exporter extension/tests/media-identity.test.mjs"
