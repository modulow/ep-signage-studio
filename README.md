# EP Signage Studio

A browser-based editor for the Brux and Lux signage presentations. Open
`index.html` in a current version of Edge or Chrome, or use the published
GitHub Pages site. No server or build step is required.

The entry screen is visual only, not an authentication or security feature.
The code and all bundled content are public.

Choose a project, edit its slides and use **Export Brux** or **Export Lux** to
download the PowerPoint presentation. Use **Save project** to download a JSON
backup of project edits; use **Open project** to restore it.

Course library changes are stored in the current browser's local IndexedDB,
not shared between users or devices. **Save library** downloads a backup; drop
that JSON file onto the library to restore it. Browser data can be cleared, so
keep backups of important work.

The published site and bundled default content are public. Project and library
edits remain in your browser unless you save and share the downloaded files.
The bundled QR code library's licence is in `app/vendor/LICENSE-qrcode.txt`.
