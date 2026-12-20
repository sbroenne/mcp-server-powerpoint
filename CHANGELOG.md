# Changelog

## [0.3.5] - 2026-12-20

### Patch Changes

- [#131](https://github.com/sbroenne/mcp-server-powerpoint/pull/131) [`6d05ce6`](https://github.com/sbroenne/mcp-server-powerpoint/commit/6d05ce65d9b655755f3aacad07610ebca79fba4f) Thanks [@sbroenne](https://github.com/sbroenne)! - Keep the PowerPoint MCP server from accumulating threads and handles during long idle sessions on Windows. The server still exits when its client disconnects.

## [0.3.4] - 2026-10-24

### Patch Changes

- [#118](https://github.com/sbroenne/mcp-server-powerpoint/pull/118) [`336d827`](https://github.com/sbroenne/mcp-server-powerpoint/commit/336d827060dd217f27d6e750606329d141f39415) Thanks [@sbroenne](https://github.com/sbroenne)! - Make package descriptions and introductory guides explain what you can do with PowerPoint before installation details. Clearly identify AI assistant and command-line options, Windows x64 and ARM64 packages, and the requirement for desktop Microsoft PowerPoint.

- [#116](https://github.com/sbroenne/mcp-server-powerpoint/pull/116) [`ac820ca`](https://github.com/sbroenne/mcp-server-powerpoint/commit/ac820ca5311100521cc8f20b58cb4442509f1ecb) Thanks [@sbroenne](https://github.com/sbroenne)! - Keep existing PowerPoint sessions available after cancelled commands or expired waits, and show unfinished work and later failures in session lists. Keep service status and shutdown responsive while editing is busy, and leave unsaved presentations open when the service stops instead of terminating PowerPoint. Update dependencies and ensure `service start --pipe-name` uses the requested service.
  
  Track clipboard waits as part of the running request, and keep service controls available when recorded PowerPoint processes cannot be checked. Preserve support for VS Code 1.125; retain the previous video-tool version because the newer version adds dependencies outside the repository's accepted licenses.
  
  Keep late PowerPoint results regardless of completion order, include presentation validation and file-copy failures in session status, and prevent closing from removing a session while another request is starting.
  
  Do not let cancellation change another request's status, or let closing one presentation re-enable prompts that interrupt another automated presentation.
  
  Clear idle service connections without interrupting running commands, report tracking-record lock problems as warnings, and preserve failures returned after a wait has expired.

## [0.3.2] - 2026-10-08

### Major Changes

- [#111](https://github.com/sbroenne/mcp-server-powerpoint/pull/111) [`66fe287`](https://github.com/sbroenne/mcp-server-powerpoint/commit/66fe2876ca63d32d6707107039129e53571a8807) Thanks [@sbroenne](https://github.com/sbroenne)! - MCP callers must use `presentation_session_id` for presentation lifecycle inputs and returned session IDs.
  The previous `sessionId` MCP spelling is no longer accepted. The CLI and internal session APIs
  are unchanged.

### Minor Changes

- [#111](https://github.com/sbroenne/mcp-server-powerpoint/pull/111) [`66fe287`](https://github.com/sbroenne/mcp-server-powerpoint/commit/66fe2876ca63d32d6707107039129e53571a8807) Thanks [@sbroenne](https://github.com/sbroenne)! - Replace bundled skill reference catalogs with concise MCP and CLI entry skills, publish the full
  guides on the documentation site, and add an optional deck-design skill.

- [#110](https://github.com/sbroenne/mcp-server-powerpoint/pull/110) [`2dd238a`](https://github.com/sbroenne/mcp-server-powerpoint/commit/2dd238af0c398424f6bf767988950fc5bcdb0ec7) Thanks [@sbroenne](https://github.com/sbroenne)! - Picture tools now offer full crop-frame editing, transparency controls, relative brightness and contrast adjustments, and automatic image compression at PowerPoint-style resolution presets. Picture insertion also supports an explicit compression mode.

- [#111](https://github.com/sbroenne/mcp-server-powerpoint/pull/111) [`66fe287`](https://github.com/sbroenne/mcp-server-powerpoint/commit/66fe2876ca63d32d6707107039129e53571a8807) Thanks [@sbroenne](https://github.com/sbroenne)! - Add explicitly read-only MCP aliases for inspection actions and a bounded slide overview.

### Patch Changes

- [#109](https://github.com/sbroenne/mcp-server-powerpoint/pull/109) [`6aa8978`](https://github.com/sbroenne/mcp-server-powerpoint/commit/6aa897826282d9f398661b47baa78226cff1c074) Thanks [@sbroenne](https://github.com/sbroenne)! - **Adding several charts in a row works again** ([#108](https://github.com/sbroenne/mcp-server-powerpoint/issues/108)): chart actions (`add-chart`, `get-chart-data`, `add-series`, `replace-chart-data`) left PowerPoint's chart data window ("Chart in Microsoft PowerPoint" in Excel) open. The next `add-chart` then failed with "The chart data grid is already open". Each chart action now closes that window when it finishes, so the next chart can be added straight away and no stray Excel window is left on screen.

- [#111](https://github.com/sbroenne/mcp-server-powerpoint/pull/111) [`66fe287`](https://github.com/sbroenne/mcp-server-powerpoint/commit/66fe2876ca63d32d6707107039129e53571a8807) Thanks [@sbroenne](https://github.com/sbroenne)! - Keep MCP requests responsive during PowerPoint work, honor cancellation without closing unrelated
  presentations, and reclaim sessions created after cancellation. Preserve Core parameter documentation
  in generated tool descriptions, reject missing or blank session identifiers before dispatch, and
  clarify session ownership, call ordering, and safe handling of presentation contents.
  
  Reject session startup after shutdown and avoid quitting a shared PowerPoint application while
  other presentations remain open.

## [0.3.1] - 2026-10-07

### Patch Changes

- [#104](https://github.com/sbroenne/mcp-server-powerpoint/pull/104) [`bf9a6e5`](https://github.com/sbroenne/mcp-server-powerpoint/commit/bf9a6e50205e67e7011774e129cc465ebde892d6) Thanks [@sbroenne](https://github.com/sbroenne)! - **Standalone downloads work with PowerPoint again** ([#103](https://github.com/sbroenne/mcp-server-powerpoint/issues/103)): the MCP Server and CLI `.exe` downloads, and the npm packages and Claude Desktop bundle that use them, failed every PowerPoint action with "Built-in COM has been disabled via a feature switch". They are no longer trimmed, so creating and opening presentations works again. The downloads are larger as a result. The NuGet .NET tools were not affected.

## [0.3.0] - 2026-10-02

### Minor Changes

- [#99](https://github.com/sbroenne/mcp-server-powerpoint/pull/99) [`9affc57`](https://github.com/sbroenne/mcp-server-powerpoint/commit/9affc57786da5395145fbbc7308c35ae75731da5) Thanks [@sbroenne](https://github.com/sbroenne)! - Add npm launchers and native Windows x64/ARM64 runtime packages for the MCP server and `pptcli`. Agent plugins and the Claude Desktop bundle now launch the public npm packages through `npx`, so those installation paths require Node.js 18 or later.
  
  Modernize MCP responses with structured content, generated output schemas, stricter pre-dispatch argument validation, and cancellation-aware calls while retaining text JSON compatibility.
  
  Harden the metadata-only MCPB build, add native x64 and ARM64 VS Code packages, and improve extension startup diagnostics for Windows and desktop PowerPoint prerequisites.

## [0.2.1] - 2026-09-28

### Minor Changes

- [#88](https://github.com/sbroenne/mcp-server-powerpoint/pull/88) [`3cbf441`](https://github.com/sbroenne/mcp-server-powerpoint/commit/3cbf44184b27c13abac29c3c33ae90f568bcd9d0) Thanks [@trsdn](https://github.com/trsdn)! - Add editable WordArt creation and independent 3D shape rotation controls to both the MCP server and CLI. 3D rotations can update individual axes without changing the shape's existing 2D rotation.

- [#90](https://github.com/sbroenne/mcp-server-powerpoint/pull/90) [`dc67ab6`](https://github.com/sbroenne/mcp-server-powerpoint/commit/dc67ab6c89aac50aac1eae00008648e8ce2c946e) Thanks [@trsdn](https://github.com/trsdn)! - Add `customshow` tool for named custom slide shows: list, create, and delete curated, ordered subsets of a presentation's slides, so one deck can be reused for different audiences without duplicating slides.

- [#82](https://github.com/sbroenne/mcp-server-powerpoint/pull/82) [`8835dc1`](https://github.com/sbroenne/mcp-server-powerpoint/commit/8835dc19d093bf1239d256951b45a186b67176f8) Thanks [@trsdn](https://github.com/trsdn)! - Add `textframe` find-text and replace-text actions to MCP and CLI for literal matching in one selected shape. Find reports 1-based match positions; replace supports deletion, case and whole-word options, preserves character formatting outside matches, and never searches inserted text again.

- [#83](https://github.com/sbroenne/mcp-server-powerpoint/pull/83) [`723bb2f`](https://github.com/sbroenne/mcp-server-powerpoint/commit/723bb2fd6836ad3e99dfecc72a9e3f3be3006504) Thanks [@trsdn](https://github.com/trsdn)! - Add native shape alignment and distribution to MCP and CLI. Align six directions or
  distribute horizontal/vertical edge gaps against the selection or slide, with
  selection validation before movement and no resizing or regrouping.

- [#89](https://github.com/sbroenne/mcp-server-powerpoint/pull/89) [`ba5af55`](https://github.com/sbroenne/mcp-server-powerpoint/commit/ba5af5529b2a7666d8182599c9b7e69d70e7df4b) Thanks [@trsdn](https://github.com/trsdn)! - **Attached connectors** (`shape(action: "add-attached-connector", ...)`): adds a connector shape
  whose endpoints stay glued to connection sites on two existing shapes, so the connection is
  preserved when either shape is moved. Previously, `add-connector` only supported free-floating
  connectors between fixed coordinates.

- [#87](https://github.com/sbroenne/mcp-server-powerpoint/pull/87) [`ffeb999`](https://github.com/sbroenne/mcp-server-powerpoint/commit/ffeb9993973c09e1225b6ce3c806194fe1f6e7ca) Thanks [@trsdn](https://github.com/trsdn)! - Add `shape copy-formatting` to apply one existing shape's appearance to another without replacing the target's content or geometry.

- [#91](https://github.com/sbroenne/mcp-server-powerpoint/pull/91) [`1c85214`](https://github.com/sbroenne/mcp-server-powerpoint/commit/1c85214da12bfe37711ac56e2a3649dc49327c73) Thanks [@trsdn](https://github.com/trsdn)! - Add `shape duplicate` to create an independently editable copy of a shape on the same slide, and `shape copy-to-slide` to copy a shape to another slide in the same presentation via PowerPoint's native copy/paste.

- [#92](https://github.com/sbroenne/mcp-server-powerpoint/pull/92) [`5864aa8`](https://github.com/sbroenne/mcp-server-powerpoint/commit/5864aa8a43701d0a7f123352d9b9db12af525031) Thanks [@trsdn](https://github.com/trsdn)! - Add the `shape merge` action for PowerPoint boolean drawing operations: union, combine, intersect, subtract, and fragment.

- [#84](https://github.com/sbroenne/mcp-server-powerpoint/pull/84) [`1f60e88`](https://github.com/sbroenne/mcp-server-powerpoint/commit/1f60e88094527b22218ad5ae6ce8fd11cdcd9d26) Thanks [@trsdn](https://github.com/trsdn)! - Add slide visibility controls for excluding slides from slide-show playback and showing or hiding inherited master shapes.

- [#85](https://github.com/sbroenne/mcp-server-powerpoint/pull/85) [`bb0f9a6`](https://github.com/sbroenne/mcp-server-powerpoint/commit/bb0f9a612f08e9ac6b0e3ef56433016674a81076) Thanks [@trsdn](https://github.com/trsdn)! - Read major and minor theme fonts for any slide master with `master get-theme-fonts` in the CLI or the matching MCP action. Results preserve the Latin, complex-script, and East Asian language slots so new text can follow the selected template's intended typography.

## [0.2.0] - 2026-09-11

### Minor Changes

- [#77](https://github.com/sbroenne/mcp-server-powerpoint/pull/77) [`8e5d253`](https://github.com/sbroenne/mcp-server-powerpoint/commit/8e5d2539a1ccc9f3acf8bae93eb12d26a993c59e) Thanks [@trsdn](https://github.com/trsdn)! - Add four editable slide composition recipes to the shared agent guidance, with
  content limits and reproducible PowerPoint-rendered examples in 16:9 and 4:3.

- [#76](https://github.com/sbroenne/mcp-server-powerpoint/pull/76) [`51d9801`](https://github.com/sbroenne/mcp-server-powerpoint/commit/51d980109d5ecf5177197cb41dbd2107fb0c6d2d) Thanks [@trsdn](https://github.com/trsdn)! - Read the twelve named theme colors for any slide master with `master get-theme-colors` in the CLI or the matching MCP action. Palette colors are returned as RGB hex strings so new shapes and charts can match the selected template without guessing its accent colors.

## [0.1.8] - 2026-09-11

### Patch Changes

- [#75](https://github.com/sbroenne/mcp-server-powerpoint/pull/75) [`090c8b1`](https://github.com/sbroenne/mcp-server-powerpoint/commit/090c8b1e58bd419a700a62e2d03898e3f5015637) Thanks [@sbroenne](https://github.com/sbroenne)! - **Reliable failed startup cleanup** ([#72](https://github.com/sbroenne/mcp-server-powerpoint/issues/72)): PowerPoint processes created by a timed-out presentation open are now terminated using their verified process identity instead of being left running.

## [0.1.6] - 2026-08-27

### Patch Changes

- [#58](https://github.com/sbroenne/mcp-server-powerpoint/pull/58) [`c877caf`](https://github.com/sbroenne/mcp-server-powerpoint/commit/c877caf475c72ecb34da3cb6c477a502b5fb1d3c) Thanks [@sbroenne](https://github.com/sbroenne)! - Add generated `media` MCP and CLI commands for embedded, link-only, or linked-and-saved audio/video
  insertion and native PowerPoint media metadata read-back. Generated Core validation failures now
  propagate as failed service responses while preserving their original structured result payload
  for service clients.

- [#53](https://github.com/sbroenne/mcp-server-powerpoint/pull/53) [`59efa7b`](https://github.com/sbroenne/mcp-server-powerpoint/commit/59efa7b7dcc289dd840d1f5439fc347ac9846768) Thanks [@sbroenne](https://github.com/sbroenne)! - Add `save-as` and `save-copy-as` presentation operations to the MCP server and CLI. Save As moves
  the active session to the new file only after PowerPoint succeeds, while Save Copy As preserves the
  active file and session path. Both operations validate formats, paths, and explicit overwrite intent.

- [#52](https://github.com/sbroenne/mcp-server-powerpoint/pull/52) [`3ae9291`](https://github.com/sbroenne/mcp-server-powerpoint/commit/3ae9291bc5b11bf065e2a2bb214f1c6e74ccf008) Thanks [@sbroenne](https://github.com/sbroenne)! - Add typed `get-final` and `set-final` presentation operations to the MCP server and CLI, with
  persistent round-trip behavior and clear guidance that Mark as Final is advisory rather than
  security.

- [#57](https://github.com/sbroenne/mcp-server-powerpoint/pull/57) [`fa11f78`](https://github.com/sbroenne/mcp-server-powerpoint/commit/fa11f785d7dbffc3e4723bb95fd4cdc4ed6a0a83) Thanks [@sbroenne](https://github.com/sbroenne)! - Add linked-picture insertion and shape-level link inspection, refresh, automatic-update where
  supported by PowerPoint, and break-link operations while preserving embedded pictures as the
  default.

- [#54](https://github.com/sbroenne/mcp-server-powerpoint/pull/54) [`d046fdf`](https://github.com/sbroenne/mcp-server-powerpoint/commit/d046fdfb654dc9d38bbdc811b2e006bf6de904a7) Thanks [@sbroenne](https://github.com/sbroenne)! - Add case-insensitive string tags to presentations, slides, and shapes through matching MCP and CLI
  `set-tag`, `get-tag`, `list-tags`, and `delete-tag` actions.

- [#56](https://github.com/sbroenne/mcp-server-powerpoint/pull/56) [`a66c481`](https://github.com/sbroenne/mcp-server-powerpoint/commit/a66c481baee6cda13bde1e9be304417839cc7e70) Thanks [@sbroenne](https://github.com/sbroenne)! - Add chart style, color style, and data-table visibility controls to both the MCP server and CLI,
  with paired read operations so automation can verify every visual change.

- [#51](https://github.com/sbroenne/mcp-server-powerpoint/pull/51) [`fe66372`](https://github.com/sbroenne/mcp-server-powerpoint/commit/fe6637252a33a0b9f3fc09786b3cfa96e21f916b) Thanks [@sbroenne](https://github.com/sbroenne)! - PowerPoint MCP now rejects unknown or mis-cased CLI and MCP arguments, saves presentations when
  their sessions close, safely owns daemon cleanup, and ships verified Agent Skills and plugins.

## [0.1.5] - 2026-08-25

### Patch Changes

- [#49](https://github.com/sbroenne/mcp-server-powerpoint/pull/49) [`262f1be`](https://github.com/sbroenne/mcp-server-powerpoint/commit/262f1bec45e78d4c94f6d78801bcabe3d27b67da) Thanks [@sbroenne](https://github.com/sbroenne)! - Add native PDF delivery, presentation page setup and footer controls, legacy slide comments and slide import, native placeholder editing, and deterministic accessibility audits with reading-order management.

## [0.1.4] - 2026-07-28

### Patch Changes

- [#42](https://github.com/sbroenne/mcp-server-powerpoint/pull/42) [`ec2f011`](https://github.com/sbroenne/mcp-server-powerpoint/commit/ec2f01184396e7db54dac908fbfe66926620fff0) Thanks [@sbroenne](https://github.com/sbroenne)! - The MCP Server and CLI standalone `.exe` release downloads are now trimmed, reducing their download size by roughly 29% (CLI: ~185MB → ~131MB). Also fixed an intermittent failure in chart creation/data operations that could occur immediately after adding or replacing chart data.

## [0.1.1] - 2026-07-22

### Minor Changes

- [#32](https://github.com/sbroenne/mcp-server-powerpoint/pull/32) [`778240d`](https://github.com/sbroenne/mcp-server-powerpoint/commit/778240d92361e9a488847cef1502d0db5ae71ab7) Thanks [@sbroenne](https://github.com/sbroenne)! - Aligned mcp-server-powerpoint's architecture and tooling with mcp-server-excel, the
  authoritative template for this family of projects:

  - **Single MCP dispatch tool**: replaced the 12 separate presentation-related MCP tools
    with one `presentation` tool taking an `action` parameter, matching Excel's dispatch
    pattern. Added matching CLI session-management commands so the CLI and MCP Server
    remain equal, parity-checked entry points.
  - **COM object cleanup**: every `dynamic` COM object obtained inside a Core Commands
    method is now released in a `finally` block once no longer needed, instead of relying
    solely on the top-level session Application/Presentation cleanup. This closes a class
    of potential COM object leaks under heavy or long-running use.
  - **Crash-safety process tracking**: PowerPoint process IDs are now tracked in a
    process-wide registry with an `AppDomain.ProcessExit` handler that force-kills any
    still-running `POWERPNT.exe` if the host process itself terminates uncleanly (crash,
    forced kill, etc.), closing a gap versus Excel's existing crash-safety net.
  - **Ported audit scripts** from mcp-server-excel: `check-com-leaks.ps1`,
    `check-success-flag.ps1`, `check-dynamic-casts.ps1`, and a new
    `check-core-interface-completeness.ps1` tailored to this project's
    generate-enums-from-interface architecture. All are wired into the pre-commit hook.
  - Corrected stale documentation (tool/operation/domain counts) across the README,
    docs site, and skills files.

  No behavior change for existing MCP tool calls beyond the dispatch-tool consolidation;
  CLI commands are unaffected.

### Patch Changes

- [#26](https://github.com/sbroenne/mcp-server-powerpoint/pull/26) [`ddb6808`](https://github.com/sbroenne/mcp-server-powerpoint/commit/ddb68080460e6f1a6b9e8d0c86e309874cf6ae1d) Thanks [@sbroenne](https://github.com/sbroenne)! - Aligned the project's public-facing docs with the leading sister project
  `mcp-server-excel`: ported the daily GitHub star-history chart. Added
  `scripts/Update-StarHistory.ps1` (generates a theme-aware SVG from live
  stargazer data) and wired it into the `deploy-gh-pages` workflow with a daily
  schedule, then added a "GitHub Star History" section to both the README and the
  docs-site homepage. The generated SVG is produced in CI and gitignored, mirroring
  Excel's setup. Repository description, homepage URL, and topics were also updated
  to match Excel's format.

- [#33](https://github.com/sbroenne/mcp-server-powerpoint/pull/33) [`9663e7a`](https://github.com/sbroenne/mcp-server-powerpoint/commit/9663e7a7be95ff6778c22b21de5d833be801c351) Thanks [@sbroenne](https://github.com/sbroenne)! - **Fixed stale tool/operation counts** (#33): the docs advertised "132
  operations" even though the `image` tool gained `set-crop`/`get-crop` a while
  back, bringing the real total to 134 operations across 13 tools. Fixed across
  the README, MCP Server README, mcpb README, and the public docs site.

  Also replaced the old path-filtered build workflows with a single CI Gate
  workflow that runs on every pull request, and added a documentation
  count-check to the pre-commit hook so this kind of drift is caught
  automatically going forward.

- [#35](https://github.com/sbroenne/mcp-server-powerpoint/pull/35) [`3f72dae`](https://github.com/sbroenne/mcp-server-powerpoint/commit/3f72dae2d4203af5233fe90245e3e0bc8772ed41) Thanks [@sbroenne](https://github.com/sbroenne)! - **Critical repo review remediation** — a pass comparing this repo against
  `mcp-server-excel` (the architectural template) surfaced several gaps, now
  fixed:

  - Added `get-font-size`, `get-bold`, and `get-font-color` operations to the
    `textframe` tool (previously only the `set-` variants existed), bringing
    the total to 137 operations across 13 tools.
  - Fixed several COM reference leaks in the Chart/Shape/Image/Animation/
    Presentation/Slide commands — every manually-acquired COM object is now
    released via `ComUtilities.Release` in a `finally` block.
  - Fixed ComInterop lifecycle bugs and removed dead code left over from the
    original Excel-to-PowerPoint port (`ServiceRegistryGenerator`'s unused
    `GetShortAlias` helper and stray `excelcli` string references).
  - Reverted an in-progress window-hiding change that had broken embedded-chart
    OLE activation — PowerPoint windows remain visible, matching documented
    behavior.
  - Aligned CI workflows, `Directory.Build.*`, `Packages.props`, manifest,
    `.gitattributes`, `.editorconfig`, `SECURITY.md`, `PRIVACY.md`, dependabot
    config, and issue templates with the `mcp-server-excel` template repo.

- [#29](https://github.com/sbroenne/mcp-server-powerpoint/pull/29) [`8a268ca`](https://github.com/sbroenne/mcp-server-powerpoint/commit/8a268ca1bfd2adfc57a59a0b39c87ed8f98c089f) Thanks [@sbroenne](https://github.com/sbroenne)! - Improved SEO for the public docs site (powerpointmcpserver.dev): added a
  branded 1200x630 Open Graph/Twitter card image, richer `SoftwareApplication`
  structured data (image, MIT license, `sameAs` links to GitHub and NuGet), a
  `WebSite`+`Person` JSON-LD graph, and per-page `BreadcrumbList` structured
  data for interior pages. Also sped up `scripts/pre-commit.ps1` for
  docs-only commits (including `gh-pages/` website changes) by fully skipping
  the Release build and Core test gates when no compiled code changed.

## [0.1.0] - 2026-07-11

### Minor Changes

- [#23](https://github.com/sbroenne/mcp-server-powerpoint/pull/23) [`5b5b21a`](https://github.com/sbroenne/mcp-server-powerpoint/commit/5b5b21a77cff2f7dd666d1bf404bc0ac781f9bc2) Thanks [@sbroenne](https://github.com/sbroenne)! - Add `chart(action: "replace-chart-data", ...)` to wholesale-replace an existing chart's
  categories, series names, and values in a single call, including changing the category count.
  `series_values` is a flat, series-major array (all values for the first series, then the second,
  etc.), avoiding the previous delete-shape-and-recreate workaround for editing chart data in place.

- [#19](https://github.com/sbroenne/mcp-server-powerpoint/pull/19) [`e8b989d`](https://github.com/sbroenne/mcp-server-powerpoint/commit/e8b989d48180812f905000e21810ee9aa33b7792) Thanks [@sbroenne](https://github.com/sbroenne)! - Add document properties management to the Presentation domain: `set_document_property` /
  `get_document_property` for built-in metadata (Title, Subject, Author, Keywords, Comments,
  Category, Manager, Company), and `set_custom_property` / `get_custom_property` /
  `remove_custom_property` for user-defined custom document properties.

- [#22](https://github.com/sbroenne/mcp-server-powerpoint/pull/22) [`4db42d8`](https://github.com/sbroenne/mcp-server-powerpoint/commit/4db42d843f7f446b5515553d4b868c653265a524) Thanks [@sbroenne](https://github.com/sbroenne)! - Add gradient background support to the `slide` and `master` domains:
  `set-gradient-background` / `get-gradient-background` set or read a two-color gradient fill
  (style is an `MsoGradientStyle` name — `msoGradientHorizontal`, `msoGradientVertical`,
  `msoGradientDiagonalUp`, `msoGradientDiagonalDown`, `msoGradientFromCorner`,
  `msoGradientFromTitle`, `msoGradientFromCenter` — plus a `1`-`4` variant). `slide`'s version
  overrides a single slide's background (same override semantics as the existing
  `set-background-color`); `master`'s version sets the gradient for every slide that inherits from
  the master.

- [#17](https://github.com/sbroenne/mcp-server-powerpoint/pull/17) [`380b289`](https://github.com/sbroenne/mcp-server-powerpoint/commit/380b28930f57510e08be41dd341d67447e516d36) Thanks [@sbroenne](https://github.com/sbroenne)! - Add hyperlink management to the Shape domain: `set-hyperlink`, `get-hyperlink`, and `remove-hyperlink` actions let callers attach, inspect, and clear mouse-click hyperlinks (with optional screen tip text) on any shape.

- [#21](https://github.com/sbroenne/mcp-server-powerpoint/pull/21) [`4c8f7c4`](https://github.com/sbroenne/mcp-server-powerpoint/commit/4c8f7c49dc92de6eaf723968b00dc745d34272b3) Thanks [@sbroenne](https://github.com/sbroenne)! - Add picture-effect actions to the `image` domain: `set-brightness-contrast`/`get-brightness-contrast`
  (adjust brightness and contrast, each a float in `[0, 1]`) and `set-recolor`/`get-recolor` (recolor
  a picture to grayscale, black-and-white, watermark, or automatic/no recolor via
  `msoPictureAutomatic`, `msoPictureGrayscale`, `msoPictureBlackAndWhite`, `msoPictureWatermark`).

- [#20](https://github.com/sbroenne/mcp-server-powerpoint/pull/20) [`845737e`](https://github.com/sbroenne/mcp-server-powerpoint/commit/845737edf9fb30d8bfcada25555bd90e243fe2ed) Thanks [@sbroenne](https://github.com/sbroenne)! - Add parameterized shape effects: drop shadow (color/transparency/blur/offset), glow, reflection, soft edge, and 3D bevel. Extends the existing `set-shadow`/`get-shadow` actions with optional formatting parameters (backward compatible) and adds new `set-glow`/`get-glow`, `set-reflection`/`get-reflection`, `set-soft-edge`/`get-soft-edge`, and `set-bevel`/`get-bevel` actions to the `shape` MCP tool.

- [#15](https://github.com/sbroenne/mcp-server-powerpoint/pull/15) [`41dd351`](https://github.com/sbroenne/mcp-server-powerpoint/commit/41dd35106e30a7ec66c87ba747eb206bd0e58179) Thanks [@sbroenne](https://github.com/sbroenne)! - Added a new `smartart` tool for creating and editing SmartArt diagrams: `add-smart-art` (from
  any built-in gallery layout, e.g. "Basic Process", "Organization Chart"), `add-node`,
  `add-child-node`, `set-node-text`, `get-node-text`, `delete-node`, and `get-node-count`.

- [#24](https://github.com/sbroenne/mcp-server-powerpoint/pull/24) [`a2fc594`](https://github.com/sbroenne/mcp-server-powerpoint/commit/a2fc59460e83379c12743982b4ca18efeb47ba53) Thanks [@sbroenne](https://github.com/sbroenne)! - Add `textframe(action: "set-autosize"/"get-autosize", ...)` to control a shape's text-frame
  auto-fit behavior (`ppAutoSizeNone`, `ppAutoSizeShapeToFitText`, `ppAutoSizeTextToFitShape`),
  matching PowerPoint's "Resize shape to fit text" / "Shrink text on overflow" options.

### Patch Changes

- [#16](https://github.com/sbroenne/mcp-server-powerpoint/pull/16) [`fbaf960`](https://github.com/sbroenne/mcp-server-powerpoint/commit/fbaf960051571bd6ca92a0d37db5dfe93c85947f) Thanks [@sbroenne](https://github.com/sbroenne)! - Add a short "Also automating spreadsheets?" tip right after the README's hero section, linking to Excel MCP Server, mirroring the same repositioning done on the docs homepage.

- [#12](https://github.com/sbroenne/mcp-server-powerpoint/pull/12) [`fc05b46`](https://github.com/sbroenne/mcp-server-powerpoint/commit/fc05b46d153083f3e437f779a5d48b45dab3fffc) Thanks [@sbroenne](https://github.com/sbroenne)! - Restructured the documentation site homepage to match the sister
  `mcp-server-excel` project's structure: removed the redundant "Quick install"
  card grid from the homepage (installation already has its own dedicated
  page), split "How it works" out into a new `architecture.md` page, and split
  "Related projects" out into a new `related-projects.md` page. Also fixed the
  last remaining stale "31 tools across 10 domains" references in
  `installation.md`, `mcp-server.md`, and `mcpb/README.md` to the current
  18-tool / ~98-operation / 12-domain count.

- [#25](https://github.com/sbroenne/mcp-server-powerpoint/pull/25) [`0f4fcd8`](https://github.com/sbroenne/mcp-server-powerpoint/commit/0f4fcd8da984fb8c61ec64ecaa6c394d3af1d6bb) Thanks [@sbroenne](https://github.com/sbroenne)! - **Release automation: auto-merge the changelog PR.** The post-release step that opens the `chore/changelog-vX` PR now also merges it (queued auto-merge, falling back to an immediate squash merge). Previously the PR was only created and left open until a maintainer merged it by hand, which could leave releases with a stale/missing CHANGELOG on `main`.

- [#11](https://github.com/sbroenne/mcp-server-powerpoint/pull/11) [`87e5d42`](https://github.com/sbroenne/mcp-server-powerpoint/commit/87e5d421daa2b1577010da47b4ca9848ea1128cf) Thanks [@sbroenne](https://github.com/sbroenne)! - Fixed the "What You Can Do" section of the root README and rewrote
  `gh-pages/docs/features.md` and `src/PowerPointMcp.McpServer/README.md`, which
  all still described the old 31-tool/10-domain architecture. They now
  correctly document the current 18-tool, ~98-operation, 12-domain surface,
  including the previously undocumented Template, Master, and Animation
  domains.

- [#10](https://github.com/sbroenne/mcp-server-powerpoint/pull/10) [`9b0b70e`](https://github.com/sbroenne/mcp-server-powerpoint/commit/9b0b70e0ee470ff63a40f1df8f9facd574ab4c6e) Thanks [@sbroenne](https://github.com/sbroenne)! - Fixed the root README: corrected the "How It Works" diagram to reflect the
  actual shared `PowerPointMcp Service` + Core Commands architecture (it
  previously omitted the service layer), and removed a broken/non-existent
  "HeyGen MCP Server" link from Related Projects.

- [#27](https://github.com/sbroenne/mcp-server-powerpoint/pull/27) [`794366c`](https://github.com/sbroenne/mcp-server-powerpoint/commit/794366c0e3fcd351c842f69544aea414ae258845) Thanks [@sbroenne](https://github.com/sbroenne)! - Fix the release workflow's "Update Extension Version" step failing with "Version not changed"
  whenever the release version coincidentally matches the VS Code extension's fixed baseline
  version (0.1.0, never committed back to the repo since the bump is ephemeral per-run). Adds
  `--allow-same-version` to the `npm version` call.

- [#14](https://github.com/sbroenne/mcp-server-powerpoint/pull/14) [`94a7cf0`](https://github.com/sbroenne/mcp-server-powerpoint/commit/94a7cf0215e1ff7246ec7f538f79c54d13df41b3) Thanks [@sbroenne](https://github.com/sbroenne)! - Move the "Also automating spreadsheets?" sister-project tip on the docs homepage to appear directly under the hero callout instead of at the bottom of the page.

## [0.0.2] - 2026-07-09

### Patch Changes

- [#7](https://github.com/sbroenne/mcp-server-powerpoint/pull/7) [`4bd5377`](https://github.com/sbroenne/mcp-server-powerpoint/commit/4bd5377c359017f75a7af74c0036aa76e2396a53) Thanks [@sbroenne](https://github.com/sbroenne)! - Replaced manual `CHANGELOG.md` editing and the fragile awk/sed-based release-notes
  extraction with [changesets](https://github.com/changesets/changesets): contributors
  now add a small `.changeset/*.md` fragment describing their change, CI enforces one
  is present (or the `skip-changelog` label), and `scripts/Build-Changelog.ps1`
  compiles pending fragments into `CHANGELOG.md` and the GitHub Release body at
  release time. See `docs/RELEASE-STRATEGY.md` for the full process.

- [#7](https://github.com/sbroenne/mcp-server-powerpoint/pull/7) [`4bd5377`](https://github.com/sbroenne/mcp-server-powerpoint/commit/4bd5377c359017f75a7af74c0036aa76e2396a53) Thanks [@sbroenne](https://github.com/sbroenne)! - Added PowerPoint-branded icon assets for the VS Code extension, the MCPB bundle,
  and the gh-pages documentation site, replacing the generic/missing icons used
  previously.

All notable changes to the PowerPoint MCP Server are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.0.1] - 2026-07-09

### Added

- **MCP server** with 31 tools across 10 domains: Presentation (create, open,
  save, close, list sessions), Slide (add, count, delete), Shape (rectangle, text
  box, count, delete, position, size), Text (set/get text, font size, bold, font
  color), Table (add, set/get cell text), Notes (set/get), Layout (set/get),
  Image (add picture), Chart (add, get data), and Export (slide / all slides to
  image) for visual verification.
- **Live PowerPoint COM automation** via an STA thread with an OLE message
  filter; one long-lived session per open presentation, addressed by `sessionId`.
- **Resilient shutdown**: sessions are disposed on host shutdown with exponential
  backoff so no `POWERPNT.exe` process is orphaned.
- **Non-blocking `create_presentation`**: creates and keeps the deck open,
  returning a `sessionId` immediately (~2s instead of ~90-210s).
- **Distribution**: NuGet .NET tools (`Sbroenne.PowerPointMcp.McpServer` →
  `mcp-powerpoint`, `Sbroenne.PowerPointMcp.CLI` → `pptcli`), MCP Registry
  manifest, and a Claude Desktop MCPB bundle.
- **Agent skill pack** and documentation site at
  [powerpointmcpserver.dev](https://powerpointmcpserver.dev).

[0.0.1]: https://github.com/sbroenne/mcp-server-powerpoint/releases/tag/v0.0.1
