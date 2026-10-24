## KitchenSink4Word Quickstart

**Install.** Claude Desktop: the KitchenSink4Word extension. Anywhere else:
`uvx kitchensink4word`.

**First edit.** Ask Claude: "Open report.docx and fix the citations in
section 2." It reads the outline, makes the edit after an automatic backup,
and verifies the save. If the document is open in your Word, it can edit it
live while you watch; if a change cannot be done safely, it says what stood
in the way instead of guessing.

**The habits that matter.** Point Claude at files by full path the first
time. Backups land in the document's folder before every change, so undo is
always a file away. `get_server_info` reports the server's health, version,
and whether an update exists. The server checks at most once a week, in the
background after you use a tool; when a newer version exists, your AI app shows a
short notice, or your AI mentions it once (KS4W_UPDATE_NOTICES=off turns the
notices off, KS4W_UPDATE_CHECK=off turns the check off). All ten tools are available from the first message,
so there is nothing to switch on.
