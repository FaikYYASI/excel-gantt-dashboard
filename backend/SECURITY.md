<!-- TOMBSTONE: Previous Microsoft Graph security notes removed. Local version has no external tokens or secrets. -->
No external cloud credentials are used in the local upload mode. Standard local security guidance: do not expose the upload endpoint publicly without auth, validate file type (already limited to .xlsx), and consider size limits.
