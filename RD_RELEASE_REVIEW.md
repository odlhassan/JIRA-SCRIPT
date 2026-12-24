# R&D Release Review

## Business Logic

The review opens at `/release-review` from EPR Reports. The seed adds 79 features across OmniConnect (35), Fintech Fuel (21), Digital Log (10), OmniChat (10), and OmniDocs (3). Each record has its own EPR ID. Seeding uses the legacy key to recognize existing features, including archived records, and preserves edits on restart. The total shows published feature rows. The separate achievements film does not affect the feature-video count.

Product Releases groups features by product and the explicit Release date at `/product-releases`. A product page lists all its visible releases, newest first, with inline feature videos. A date link opens just that product and date using `/product-releases/<product>/YYYY-MM-DD`. The [public hostname](AZURE_APP_SERVICE.md#product-releases-hostname) uses `/<product>/YYYY-MM-DD` and shows only Public features. An unknown product, invalid date, or date with no visible features returns HTTP 404 on the gateway.

Anyone can open the R&D Release Review and see every Published or Public feature across all five products, with the achievements film and attached recordings. Draft and Archived entries stay in management. Public also lists the feature on the separate Product Releases hostname. Manage features requires the EPR superadmin. The board briefing and History use the IPP meeting groups described below.

## Business Cases

EPR viewers can browse what the five product teams built during the September to December 2026 review and watch full feature demonstrations. The EPR superadmin can maintain briefs and the media inventory as recordings are cleared for the EPR audience.

## Examples

- `/product-releases/omnichat` lists the visible OmniChat releases. `/product-releases/omnichat/2026-12-10` contains only OmniChat features assigned to 10 December 2026. A video attached to one of those features appears in that release on both pages.
- The October–November example in the private seed appears once in the total and matches both October 27 and November 12.
- A feature with a date range from October 1 to November 30 appears in either October or November. A feature with no dates appears only when Include undated features is on.
- Removing an uploaded video from a published feature immediately moves its card to More features. An archived or draft feature is visible in management only.

## Explanations

The Overview header plays the Achievements film uploaded in Manage features. Without a film it offers the first available meeting demo. If neither exists the play button stays hidden. Present still starts the product demo sequence. History includes the same film and the searchable catalog.

As superadmin, open Manage features. On desktop the first saved feature opens alongside the catalog. On narrow screens the catalog opens first. Choose a row to open its editor and use Feature catalog to return with the same search and filters. Search matches words across the title, brief, product, and seeded feature key. Product, publication, and recording filters narrow those matches together. Clear filters restores the full catalog. The top counts cover the complete inventory. The count above the rows reports the number of matches. Use Details to edit and save a feature. Add feature starts with Draft publication and uses the selected product filter when one is set. The saved publication state controls viewer visibility. Opening another item prompts before discarding edits or a selected MP4. Open Video after saving to select and preview an MP4, then choose Attach video. EPR validates the recording and stores it in the configured private SharePoint library, Azure Blob container, or EPR App Service persistent media directory. If validation fails, the currently attached video stays active. The manager can play the current attachment, including a draft's attachment. Removing it requires confirmation.

## Front-end UI Fields

- **Viewer** · Overview, Present, meeting features, product bars, History, meeting and product selectors, recording filter and search. Open a demo for playback and Copy video link.
- **Inventory manager** · Total features, Published, and With video counts. Search features, Product, Publication, Video, Clear filters, match count, and selectable rows with the product, publication status, and recording status. Add feature opens a new draft. Achievements film opens the overview editor. Upload managed recordings expands the batch controls.
- **Feature editor** · Details and Video views for a saved feature. Feature catalog returns to the list on narrow screens. Details shows an unsaved changes indicator while editing. Product from the Release Review catalog, including OmniProcess, title up to 240 characters, brief up to 1,800 characters, up to 12 date entries using `YYYY-MM-DD` or `YYYY-MM-DD to YYYY-MM-DD`, sort order 0–99999, and Draft, Published, Public on Product Releases, or Archived visibility. Both published states share the brief and recording on R&D Release Review. Replacing a Public recording removes it from the separate public Product Releases site until explicitly approved again. Release date is an optional calendar date used for Product Releases. Features without a release date remain in Release Review and the admin catalog. Lower sort orders appear first within a release. Save feature reports a conflict if another change has updated the record.
- **Video editor** · Current video, MP4 file picker, local preview, Clear selected file, Attach video, upload progress, Cancel upload, and Remove video. Failed uploads can be retried from the picker. The manager can also initialize a private catalog and select `managed_folder` for a batch upload. The batch skips attachments that already exist and can stop after the current recording. Each transfer uses 4 MiB chunks and the configurable default maximum is 512 MiB. Cancel applies to the upload phase.

## Script Files

- `release_review.py` handles viewer, admin, validation, uploads and byte ranges. `release_review_sharepoint.py` reads and uploads SharePoint media through Microsoft Graph.
- `deploy/product_releases_gateway/gateway.py` serves the public hostname by forwarding viewer requests to EPR.
- `release_review/` contains the viewer and superadmin HTML, CSS and JavaScript. The supplied seed and overview poster ship separately as private runtime files.
- `tools/prepare_release_review.py` prepares the normalized catalog, poster and overview from the ZIP in a private directory outside the checkout.
- `tools/organize_release_review_videos.py` copies the checksum-identified recordings into product subfolders of `managed_folder` and writes a private media manifest.
- `tests/test_release_review_sharepoint.py` covers Graph range requests, uploads, and handling unusable ranges.
- `tests/test_release_review_browser.cjs` verifies desktop and emulated mobile viewer playback against a running localhost preview.
- `tests/test_release_review_manager.cjs` and `tests/release_review_manager_fixture.py` exercise the authenticated manager in Edge against a temporary local Flask inventory and MP4.
- `tests/test_release_review.py` covers authorization, seeding, revision conflicts, uploads, range reads, replacement and removal.

## Dependent & Impacted Files

`report_server.py` registers the module and supplies the persistent data location. `epr_auth.py` enforces EPR sessions, CSRF protection and the existing superadmin role. `shared-nav.js` and its served copy link the viewer under Reports. The Azure deploy workflow checks all module assets before making the package. See [Azure setup](AZURE_APP_SERVICE.md#rd-release-review).

## Table Schema

This module uses EPR's atomic private JSON pattern. The persistent `inventory.json` holds feature IDs, legacy keys for seeded rows, product, title, brief, release date, reported date ranges, sort order, visibility, revision, and optional active video metadata. The overview has its own video reference. Each video record contains an opaque ID, provider and storage reference, optional validated duration, byte count, and SHA-256 checksum. Audit actions use the existing EPR audit file. There is no SQLite migration.

## Data Flow

1. The first authorized inventory request reconciles the private runtime seed into the persistent inventory. The manager loads that inventory, computes the catalog counts and filters in the browser, and renders the selected record. Saves send the existing record revision and use the returned data to update the list and editor.
2. The briefing and Product Releases have separate pages backed by one inventory. Product Releases passes the product and optional release date to the browser. The viewer groups or filters the authorized catalog by the explicit release date. Existing records can receive a release date in the manager. The catalog assigns 10 December 2026 to the existing OmniChat Interactive Charts record once if the field is absent. The correction preserves the attached video and publication status. The Release Review shell loads the full published catalog and scoped playback URLs from the showcase API. The separate public hostname forwards only its existing shell, Public catalog and approved video paths to EPR without browser credentials. The viewer receives display fields and same-origin media URLs scoped to each feature’s visibility. EPR checks publication and selected asset identity on every read. The streaming endpoint forwards the requested byte range to the configured backend and serves MP4 inline. SharePoint range requests use a short-lived download URL resolved server-side.
3. The superadmin uploads the selected MP4 in retryable chunks to private temporary storage. The server checks the container and codecs and decodes the full file. EPR uploads the validated bytes under a fresh storage name. SharePoint uploads go into the selected product folder and store the resulting Graph item ID.
4. EPR compares the active asset with the version seen when the replacement started. If it still matches, it atomically updates the pointer and records the action in the EPR audit log. The previous file remains available to storage operators for the agreed rollback retention period.

## Local preview

Prepare the three private inputs with `python tools/prepare_release_review.py <handoff-zip> <private-directory>`. The command removes internal source map metadata from the seed, preserves all 79 briefs and copies the real overview and its poster. In a local environment with EPR auth disabled, set `EPR_RELEASE_REVIEW_LOCAL_PREVIEW` to that directory. Start `python run_server.py --no-sync --keep-cache --port 3127` and open `http://127.0.0.1:3127/release-review`. Set `EPR_RELEASE_REVIEW_LOCAL_MANAGED` to the copied `managed_folder` path to play local feature videos inline as well. The loopback server matches private manifest entries to seed features. Azure never uses these local preview settings.

To inspect the manager on the full local server, enable EPR authentication, use an EPR superadmin session, and point `EPR_RELEASE_REVIEW_DATA_DIR` at a private local inventory or a private seed. Start `python run_server.py --no-sync --keep-cache --port 3127` and open `http://127.0.0.1:3127/release-review/manage`. Without a seed or inventory the manager opens its initialization form. The viewer-only local preview setting does not grant manager access.

Run `node tests/test_release_review_manager.cjs` with Edge, the locked Node dependencies, and Python requirements installed. Set `EPR_TEST_PYTHON` when Python is in a virtual environment that is not active. Set `RELEASE_MANAGER_SCREENSHOTS` to an existing directory to capture both layouts. The test starts and stops its own loopback server and uses disposable data.

## IPP board briefing

Anyone with the /release-review link can read the published catalog, watch demos and use Present. board.html, board.css and board.js read /api/release-review/showcase. History groups features by IPP meeting date, newest first, with Older IPP meetings for unassigned records. Product, meeting, video and search filters apply together. The History header shows separate catalog totals for features, video demos and products, and includes the achievements film. Open /release-review#history to go directly to History. A feature link selects its card without opening the player until clicked. The latest published date leads Overview, including upcoming meetings. With no dated features the archive is the overview. The wave header uses the latest meeting date and shows the uploaded film duration when available. Motion pauses for playback and respects reduced motion. The dark blue bars count this meeting and the lighter segments count previous entries. Select a product to filter the adjacent list, select it again to return to highlights, or choose View all to see every feature from the meeting. A product with only earlier entries opens filtered History. Present covers one available demo per product. Feature rows show the product logo for Digital Log, Fintech Fuel, OmniChat and OmniConnect. Other products keep their icon. The page header shows the Octopus Digital wordmark (`logo-octopus-digital.png`). The PNGs are `release_review/logo-*.png`, listed in `ASSET_FILES` in `release_review.py` and in the public allowlist in `epr_auth.py`, so anonymous visitors can load them. A new logo needs both lists, a `productLogos` entry in `board.js` and a test.

In Manage features, choose IPP meeting date under Details and save. The IPP meeting filter finds dated or older rows. This optional inventory.json field (ipp_meeting_date, ISO calendar date or null) is independent of release and recorded dates. An explicit blank moves a feature to Older IPP meetings. Legacy clients that omit the field preserve the assignment. Thirteen existing IDs default to 16 December 2026 until edited. A new published entry with 2027-01-05 becomes part of the 5 January briefing and moves December to History. Drafts and archived entries stay restricted. Superadmin access is required to edit.

Copy modal link beside Close opens the recording dialog with its feature brief. Copy video link above the player shares the recording.

### Product Releases theme

The viewer keeps its original product and dated URLs, API visibility rules, search and video actions. All six product links stay visible even without releases. OmniProcess uses a temporary workflow symbol. The gateway allows review.css and review.js only. The origin combines those files with products.css, local artwork and the guarded Three.js bundle, with conditional caching. Restart the process after asset edits. The public template has no preview controls. Hover gently ripples the header and a click disperses the wave for 3.25 seconds. Reduced motion and non-WebGL devices keep the SVG.
To rebuild sea.bundle.js from release_review/ in a development environment with three@0.181.2 installed, run npx --yes esbuild@0.25.12 sea.js --bundle --minify --outfile=sea.bundle.js. Commit the compiled file alongside the source and Three license.
