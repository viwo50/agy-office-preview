# Office Preview & Versioning Rules (office-preview)

## 1. Document Delivery & Preview
- Whenever you generate or modify a `.docx`, `.pptx`, `.xlsx`, `.xls`, `.csv`, or `.pdf` file, invoke `office-preview_viewer`'s `preview_document(filePath, conversationId)` tool by default (always pass the current `conversationId` so the side-pane dropdown stays scoped to the active conversation). Spreadsheets (`.xlsx`, `.xls`, `.csv`) render natively as a ChatGPT-style interactive grid with sheet tabs, original colors, formula bar, and `Ask for changes`; `.pdf`/`.docx`/`.pptx` render with native PDF fidelity.
- Do **not** default to high-latency, high-token workflows such as rendering every page to PNG via `pdftoppm` and inspecting each page with vision tools or building image carousels.
- Only perform targeted visual spot-checks when the user explicitly asks the agent to inspect complex layout issues.

## 2. Document Editing & Versioning
- **Never overwrite originals or finalized deliverables**: Keep third-party source files and user-approved final versions read-only.
- **Update drafts in place**: For iterative edits on the same working draft (wording, figures, table adjustments), overwrite the current draft file in place instead of cluttering the directory with intermediate version numbers; `office-preview` automatically refreshes based on file modification time.
- **Create new versions at milestones**: Only save a new versioned/dated file when the user explicitly requests a snapshot, during a major structural revision, or upon final sign-off (at which point export a matching `.pdf` for distribution).
