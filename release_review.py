"""R&D Release Review with EPR authorization and private, versioned MP4 assets."""

from datetime import date
from base64 import b64encode
from functools import lru_cache
from hashlib import file_digest
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
from threading import RLock
import time
from uuid import uuid4

from flask import Response, abort, g, jsonify, make_response, render_template_string, request, send_file
from werkzeug.http import parse_range_header

from jira_oauth import save_private
from release_review_sharepoint import SharePointMedia, SharePointMediaError

ASSETS = Path(__file__).with_name("release_review")
# The read-only gateway forwards only review.css and review.js. Keep its allowlist unchanged.
@lru_cache(maxsize=2)
def viewer_bundle(name):
    original = (ASSETS / name).read_bytes()
    if name == "review.js":
        return original + b"\n;if(document.body.dataset.productReleases==='true'){\n" + (ASSETS / "sea.bundle.js").read_bytes() + b"\n}"
    def embed(match):
        path = ASSETS / match[1]
        mime = "image/svg+xml" if path.suffix == ".svg" else "image/png"
        return "url(data:" + mime + ";base64," + b64encode(path.read_bytes()).decode("ascii") + ")"
    theme = (ASSETS / "products.css").read_text(encoding="utf-8")
    return original + b"\n" + re.sub(r"url\(([a-z0-9-]+\.(?:png|svg))\)", embed, theme).encode("utf-8")


PRODUCTS = ("OmniConnect", "Fintech Fuel", "Digital Log", "OmniChat", "OmniDocs", "OmniProcess")
PRODUCT_BY_SLUG = {product.lower().replace(" ", "-"): product for product in PRODUCTS}
CHUNK_BYTES = 4 * 1024 * 1024
UPLOAD_TTL = 86400
# Existing feature IDs in the December briefing. An explicit assignment (including null) takes precedence.
DECEMBER_BRIEFING = {
    "e39b5cca24d24e7e9d6a27b951235b0c",
    "5baf2884b5d84bab9f7a6ba0557abf79",
    "cce85276d6b04b2f841937f61feb487c",
    "a67e7c58562c4474a0a39d7ed8110310",
    "cfe78b9c2ef54a41a29d00e75c06f0a1",
    "b763578201a340af8c9e14004d81f16f",
    "ec0d7d92dda9451e8057257ea69a133b",
    "74466511a7e445999980aca8fd23f634",
    "4804a548959f4820aafca3e482e1c057",
    "912ad57b96d745a787ef0fd886d8d821",
    "673cd47d6b854289bbd33ce8d70ac907",
    "6242e2aaa5084295ba0c9d5f7ef316c0",
    "617e56f84abe4c3b861c4cfefbb93583",
}
ASSET_FILES = {
    "board.css", "board.js", "review.css", "review.js", "manage.js",
    "logo-digital-log.png", "logo-fintech-fuel.png", "logo-omnichat.png", "logo-omniconnect.png",
    "logo-octopus-digital.png",
}


def validate_video(path):
    import imageio_ffmpeg

    with path.open("rb") as source:
        header = source.read(32)
    if len(header) < 16 or header[4:8] != b"ftyp" or header[8:12] == b"qt  ":
        raise ValueError("Choose an MP4 file.")
    try:
        result = subprocess.run(
            [imageio_ffmpeg.get_ffmpeg_exe(), "-nostdin", "-hide_banner", "-xerror", "-i", str(path),
             "-map", "0:v:0", "-map", "0:a:0?", "-f", "null", "-"],
            capture_output=True, text=True, errors="replace", timeout=180, check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError("Video validation timed out. Try a fast-start H.264/AAC MP4.") from exc
    # Read input stream declarations only. ffmpeg's null output declares different codecs.
    description = result.stderr.partition("Stream mapping:")[0]
    duration = re.search(r"Duration: (\d+):(\d+):([\d.]+)", description)
    codecs = re.findall(r"Video: (\w+)", description)
    audio = re.findall(r"Audio: (\w+)", description)
    if result.returncode or not duration or not codecs or codecs[0] != "h264" or (audio and audio[0] != "aac"):
        raise ValueError("The complete file must decode as an H.264 MP4 with AAC audio when present.")
    hours, minutes, seconds = map(float, duration.groups())
    return round(hours * 3600 + minutes * 60 + seconds, 2)


def feature_fields(body):
    if not isinstance(body, dict):
        raise ValueError("Supply feature details.")
    result = {}
    for field, limit in (("title", 240), ("brief", 1800)):
        value = body.get(field)
        if not isinstance(value, str) or not value.strip() or len(value.strip()) > limit:
            raise ValueError(f"Enter a {field} of up to {limit} characters.")
        result[field] = value.strip()
    product, visibility, order = (body.get(key) for key in ("product", "visibility", "sort"))
    if product not in PRODUCTS or visibility not in ("published", "public", "draft", "archived"):
        raise ValueError("Choose a product and publication status.")
    if type(order) is not int or not 0 <= order <= 99999:
        raise ValueError("Enter a sort order from 0 to 99999.")
    ranges = body.get("recorded_date_ranges")
    if not isinstance(ranges, list) or len(ranges) > 12:
        raise ValueError("Enter up to 12 date ranges.")
    dates = []
    for item in ranges:
        if not isinstance(item, list) or len(item) not in (1, 2):
            raise ValueError("Enter a start date and optional end date.")
        parsed = [date.fromisoformat(value).isoformat() for value in item if isinstance(value, str)]
        if parsed != item or parsed[0] > parsed[-1]:
            raise ValueError("Use ISO dates in ascending order.")
        dates.append(parsed)
    if "release_date" in body:
        release_date = body["release_date"]
        if release_date not in (None, "") and (
            not isinstance(release_date, str) or date.fromisoformat(release_date).isoformat() != release_date
        ):
            raise ValueError("Use a release date in YYYY-MM-DD format.")
        result["release_date"] = release_date or None
    if "ipp_meeting_date" in body:
        meeting = body["ipp_meeting_date"]
        if meeting not in (None, "") and (
            not isinstance(meeting, str) or date.fromisoformat(meeting).isoformat() != meeting
        ):
            raise ValueError("Use a calendar date for the IPP meeting.")
        result["ipp_meeting_date"] = meeting or None
    return dict(result, product=product, visibility=visibility, sort=order, recorded_date_ranges=dates)


def register_release_review(app, default_directory):
    directory = Path(os.getenv("EPR_RELEASE_REVIEW_DATA_DIR") or default_directory)
    state_path = directory / "inventory.json"
    disk_media = directory / "media"
    disk_marker = directory / "app-service-media.enabled"
    staging = directory / "staging"
    lock = RLock()
    max_bytes = int(os.getenv("EPR_RELEASE_REVIEW_MAX_BYTES", 512 * 1024 * 1024))
    account_url = os.getenv("EPR_RELEASE_REVIEW_BLOB_URL", "").rstrip("/")
    container_name = os.getenv("EPR_RELEASE_REVIEW_CONTAINER", "")
    drive_id = os.getenv("EPR_RELEASE_REVIEW_SHAREPOINT_DRIVE_ID", "")
    drive_folder = os.getenv("EPR_RELEASE_REVIEW_SHAREPOINT_FOLDER", "")
    sharepoint_enabled = bool(drive_id and drive_folder)
    storage_ready = sharepoint_enabled or bool(account_url and container_name)
    managed_path = os.getenv("EPR_RELEASE_REVIEW_LOCAL_MANAGED")
    preview_dir = os.getenv("EPR_RELEASE_REVIEW_LOCAL_PREVIEW")
    local_preview = bool(preview_dir and not os.getenv("WEBSITE_SITE_NAME") and not app.config["EPR_AUTH_ENABLED"])
    bootstrap_directory = Path(preview_dir) if local_preview else directory
    seed_path = bootstrap_directory / "seed.json"
    poster_path = bootstrap_directory / "poster.jpg"
    def disk_enabled():
        return disk_marker.is_file()

    azure = None
    sharepoint = None
    managed_root = Path(managed_path).resolve() if managed_path and local_preview else None
    local_manifest = Path(preview_dir) / "managed-media.json" if managed_root else None
    approved_manifest = directory / "approved-managed-media.json"

    def sharepoint_media():
        nonlocal sharepoint
        with lock:
            if sharepoint is None:
                from azure.identity import ManagedIdentityCredential

                sharepoint = SharePointMedia(drive_id, drive_folder, ManagedIdentityCredential())
        return sharepoint

    def managed_local_file(key):
        if not local_manifest or not local_manifest.is_file() or not key:
            return None
        asset = json.loads(local_manifest.read_text(encoding="utf8")).get(key)
        if not asset:
            return None
        candidate = (managed_root / asset["path"]).resolve()
        if candidate.is_relative_to(managed_root) and candidate.suffix.lower() == ".mp4" and candidate.is_file():
            return candidate
        return None

    def container():
        nonlocal azure
        if not account_url or not container_name:
            abort(503, "Release Review video storage is awaiting configuration.")
        with lock:
            if azure is None:
                from azure.identity import ManagedIdentityCredential
                from azure.storage.blob import ContainerClient

                azure = ContainerClient(account_url, container_name, credential=ManagedIdentityCredential(),
                                        retry_total=2, connection_timeout=10, read_timeout=30)
        return azure

    def save(state):
        directory.mkdir(parents=True, exist_ok=True)
        save_private(state_path, state)

    def inventory():
        state = json.loads(state_path.read_text(encoding="utf-8")) if state_path.exists() else {"features": {}, "overview": None}
        if not seed_path.is_file() and not state_path.is_file():
            abort(503, "Release Review is awaiting its private feature inventory.")
        seed = json.loads(seed_path.read_text(encoding="utf-8")) if seed_path.is_file() else []
        existing = {f.get("legacy_key") for f in state["features"].values()}
        added = False
        for order, fields in enumerate(seed, 1):
            if fields["legacy_key"] not in existing:
                feature_id = uuid4().hex
                state["features"][feature_id] = dict(feature_fields(dict(fields, sort=order * 10, visibility="published")),
                                                     legacy_key=fields["legacy_key"], id=feature_id, video=None, revision=1)
                added = True
        if sharepoint_enabled and approved_manifest.is_file():
            approved = json.loads(approved_manifest.read_text(encoding="utf8"))
            imports = state.setdefault("managed_imports", [])
            targets = {"overview": state}
            targets.update({f["legacy_key"]: f for f in state["features"].values() if f.get("legacy_key")})
            for key, asset in approved.items():
                if key in imports or key not in targets:
                    continue
                record = targets[key]
                field = "overview" if key == "overview" else "video"
                if not record[field]:
                    record[field] = dict(id=uuid4().hex, provider="sharepoint", path=asset["path"],
                                         bytes=asset["bytes"], sha256=asset["sha256"])
                imports.append(key)
                added = True
        # The confirmed OmniChat launch predated the release_date field.
        charts = state["features"].get("5fc33ecd38694f568a27bee72aeaf096")
        backfill_charts_date = (
            charts is not None and charts["product"] == "OmniChat"
            and charts["title"] == "Interactive Charts" and "release_date" not in charts
        )
        if backfill_charts_date:
            charts["release_date"] = "2026-12-10"
            charts["revision"] += 1
        if added or backfill_charts_date:
            save(state)
        if backfill_charts_date:
            audit(None, "release_date_backfilled", feature_id=charts["id"], release_date=charts["release_date"])
        return state

    def is_internal_viewer():
        return bool(getattr(g, "epr_user", None)) or (
            local_preview and request.remote_addr in {"127.0.0.1", "::1"}
        )

    def require_viewer():
        if not is_internal_viewer():
            abort(403)

    def require_manager():
        user = getattr(g, "epr_user", {})
        if not user.get("is_superadmin"):
            abort(403)
        return user["account_id"]

    def audit(actor, action, **fields):
        app.extensions["epr_audit"]("release_review_" + action, actor, **fields)

    def viewer_feature(feature, management=False, showcase=False):
        keys = ("id", "product", "title", "brief", "recorded_date_ranges")
        result = {key: feature[key] for key in keys}
        result["release_date"] = feature.get("release_date")
        if management or showcase:
            default_meeting = "2026-12-16" if feature["id"] in DECEMBER_BRIEFING else None
            result["ipp_meeting_date"] = feature.get("ipp_meeting_date", default_meeting)
        video = feature["video"]
        if video:
            prefix = "/api/release-review/manage/media" if management else "/api/release-review/media"
            if showcase:
                prefix = "/api/release-review/showcase/media"
            result["video_url"] = f"{prefix}/{feature['id']}/{video['id']}"
        if not video and not management and managed_local_file(feature.get("legacy_key")):
            result["video_url"] = f"/api/release-review/media/local/{feature['id']}"
        if management:
            result.update({key: feature[key] for key in ("visibility", "sort", "revision")})
            result["legacy_key"] = feature.get("legacy_key")
        return result

    def sorted_features(state):
        return sorted(state["features"].values(), key=lambda f: (f["sort"], f["title"].casefold(), f["id"]))

    def target(state, feature_id):
        if feature_id == "overview":
            return None, state["overview"]
        feature = state["features"].get(feature_id)
        if not feature:
            abort(404)
        return feature, feature["video"]

    viewer_template = (ASSETS / "index.html").read_text(encoding="utf-8")

    @app.get("/release-review")
    def release_review_page():
        return send_file(ASSETS / "board.html")

    watch_template = (ASSETS / "watch.html").read_text(encoding="utf-8")

    @app.get("/release-review/watch/<feature_id>")
    def release_review_watch(feature_id):
        with lock:
            feature, video = target(inventory(), feature_id)
            if not video or feature is None or feature["visibility"] not in ("public", "published"):
                abort(404)
            recording = viewer_feature(feature, showcase=True)
        response = make_response(render_template_string(watch_template, recording=recording))
        response.cache_control.no_store = True
        return response

    @app.get("/product-releases")
    @app.get("/product-releases/<product_slug>")
    @app.get("/product-releases/<product_slug>/<release_date>")
    def product_releases_page(product_slug=None, release_date=None):
        if product_slug is not None and product_slug not in PRODUCT_BY_SLUG:
            abort(404)
        product = PRODUCT_BY_SLUG.get(product_slug)
        if release_date is not None:
            try:
                if date.fromisoformat(release_date).isoformat() != release_date:
                    abort(404)
            except ValueError:
                abort(404)
            with lock:
                if not any(
                    row["product"] == product and row.get("release_date") == release_date
                    for row in visible_features(inventory(), is_internal_viewer())
                ):
                    abort(404)
        return render_template_string(viewer_template, title="Product Releases", product=product,
                                      product_releases=True, release_date=release_date)

    @app.get("/release-review/manage")
    def release_review_manager():
        require_manager()
        response = send_file(ASSETS / "manage.html")
        response.cache_control.private = True
        response.cache_control.no_store = True
        return response

    @app.get("/release-review-assets/<name>")
    def release_review_asset(name):
        if name == "manage.js":
            require_manager()
        if name == "showcase-poster.jpg":
            if not poster_path.is_file():
                abort(404)
            return send_file(poster_path)
        if name == "poster.jpg" and poster_path.is_file():
            require_viewer()
            return send_file(poster_path)
        if name not in ASSET_FILES:
            abort(404)
        if name in ("review.css", "review.js"):
            response = Response(viewer_bundle(name), mimetype="text/css" if name.endswith(".css") else "application/javascript")
            response.cache_control.no_cache = True
            response.add_etag()
            return response.make_conditional(request)
        return send_file(ASSETS / name)

    def visible_features(state, internal):
        scopes = ("published", "public") if internal else ("public",)
        return [row for row in sorted_features(state) if row["visibility"] in scopes]

    @app.get("/api/release-review")
    @app.get("/api/release-review/showcase")
    def release_review_inventory():
        showcase = request.path == "/api/release-review/showcase"
        internal = is_internal_viewer()
        full_review = showcase or internal
        with lock:
            state = inventory()
            overview = state["overview"] if full_review else None
            media_prefix = "/api/release-review/showcase/media" if showcase else "/api/release-review/media"
            overview_url = f"{media_prefix}/overview/{overview['id']}" if overview else None
            if internal and not overview_url and local_preview and (managed_local_file("overview") or (Path(preview_dir) / "achievements.mp4").is_file()):
                overview_url = "/api/release-review/media/local-overview"
            rows = visible_features(state, full_review)
            products = PRODUCTS if full_review else [p for p in PRODUCTS if any(f["product"] == p for f in rows)]
            return jsonify(products=products, overview_url=overview_url, public_view=not internal,
                           overview_duration=overview.get("duration") if overview else None,
                           can_manage=bool(getattr(g, "epr_user", {}).get("is_superadmin")),
                           features=[viewer_feature(f, showcase=showcase) for f in rows])

    @app.get("/api/release-review/media/local-overview")
    @app.get("/api/release-review/media/local/<feature_id>")
    def release_review_local_overview(feature_id=None):
        require_viewer()
        if not local_preview or request.headers.get("Sec-Fetch-Site") in {"same-site", "cross-site"}:
            abort(404)
        if feature_id:
            with lock:
                feature, video = target(inventory(), feature_id)
            if not feature or video or feature["visibility"] not in ("published", "public"):
                abort(404)
            source = managed_local_file(feature.get("legacy_key"))
        else:
            source = managed_local_file("overview") or Path(preview_dir) / "achievements.mp4"
        if not source or not source.is_file():
            abort(404)
        response = send_file(source, mimetype="video/mp4", conditional=True)
        response.headers["Cache-Control"] = "private, no-store"
        return response

    @app.get("/api/release-review/media/<feature_id>/<asset_id>")
    @app.get("/api/release-review/showcase/media/<feature_id>/<asset_id>")
    @app.get("/api/release-review/manage/media/<feature_id>/<asset_id>")
    def release_review_stream(feature_id, asset_id):
        management = request.path.startswith("/api/release-review/manage/")
        if management:
            require_manager()
        showcase = request.path.startswith("/api/release-review/showcase/media/")
        full_review = showcase or is_internal_viewer()
        with lock:
            feature, video = target(inventory(), feature_id)
        if not video or video["id"] != asset_id:
            abort(404)
        if not management:
            if feature is None:
                if not full_review:
                    abort(404)
            elif feature["visibility"] not in (("public", "published") if full_review else ("public",)):
                abort(404)
        if video.get("provider") == "app_service":
            source = disk_media / f"{video['id']}.mp4"
            if not source.is_file() or source.stat().st_size != video["bytes"]:
                abort(404)
            return send_file(source, mimetype="video/mp4", conditional=True, max_age=0)
        size = video["bytes"]
        raw_range = request.headers.get("Range")
        parsed = parse_range_header(raw_range)
        bounds = parsed.range_for_length(size) if parsed else None
        if raw_range and not bounds:
            return Response(status=416, headers={"Content-Range": f"bytes */{size}"})
        start, end = bounds or (0, size)
        headers = {"Accept-Ranges": "bytes", "Content-Length": str(end - start), "Cache-Control": "private, no-store"}
        if bounds:
            headers["Content-Range"] = f"bytes {start}-{end - 1}/{size}"
        chunks = None
        if request.method != "HEAD":
            from azure.core.exceptions import AzureError

            try:
                if video.get("provider") == "sharepoint":
                    if not sharepoint_enabled:
                        abort(503, "SharePoint video storage is awaiting configuration.")
                    upstream = sharepoint_media().download(video, start, end)
                    response = Response(upstream.iter_content(256 * 1024), 206 if bounds else 200, headers, mimetype="video/mp4")
                    response.call_on_close(upstream.close)
                    return response
                chunks = container().get_blob_client(video["blob"]).download_blob(offset=start, length=end-start).chunks()
            except (AzureError, SharePointMediaError) as exc:
                app.logger.warning("Release Review video stream unavailable (%s)", type(exc).__name__)
                abort(503, "Video storage is unavailable.")
        return Response(chunks, 206 if bounds else 200, headers, mimetype="video/mp4")

    @app.get("/api/release-review/manage")
    def release_review_manage_inventory():
        require_manager()
        with lock:
            if not state_path.is_file() and not seed_path.is_file():
                return jsonify(needs_bootstrap=True)
            state = inventory()
            overview = state["overview"]
            return jsonify(products=PRODUCTS, features=[viewer_feature(f, True) for f in sorted_features(state)],
                           overview_url=f"/api/release-review/manage/media/overview/{overview['id']}" if overview else None,
                           chunk_bytes=CHUNK_BYTES, max_bytes=max_bytes, storage_ready=storage_ready or disk_enabled())

    @app.post("/api/release-review/manage/bootstrap")
    def release_review_bootstrap():
        actor = require_manager()
        from PIL import Image, UnidentifiedImageError

        length = request.content_length
        if not length or length > 800_000:
            return jsonify(error="Select the private seed and JPEG poster, up to 800 KB total."), 400
        seed_upload, poster_upload = request.files.get("seed"), request.files.get("poster")
        if not seed_upload or not poster_upload:
            return jsonify(error="Select the seed JSON and JPEG poster."), 400
        try:
            rows = json.load(seed_upload)
            if not isinstance(rows, list) or not 1 <= len(rows) <= 500:
                raise ValueError("Invalid feature list.")
            normalized = []
            keys = set()
            for row in rows:
                key = row["legacy_key"]
                if not isinstance(key, str) or not re.fullmatch(r"f[1-9][0-9]{0,3}", key) or key in keys:
                    raise ValueError("Invalid or duplicate seed feature key.")
                keys.add(key)
                clean = feature_fields(dict(row, visibility="published", sort=10))
                clean.pop("visibility")
                clean.pop("sort")
                normalized.append(dict(clean, legacy_key=key))
            with Image.open(poster_upload.stream) as image:
                if image.format != "JPEG" or image.width * image.height > 12_000_000:
                    raise ValueError("Invalid JPEG poster.")
                image.verify()
            poster_upload.stream.seek(0)
            poster = poster_upload.read()
        except (ValueError, TypeError, KeyError, OSError, UnidentifiedImageError, Image.DecompressionBombError):
            return jsonify(error="The seed or poster is invalid."), 422
        with lock:
            if state_path.exists() or seed_path.exists():
                return jsonify(error="Release Review is already initialized."), 409
            directory.mkdir(parents=True, exist_ok=True)
            disk_media.mkdir(exist_ok=True)
            poster_path.write_bytes(poster)
            disk_marker.touch()
            save_private(seed_path, normalized)
            inventory()
            audit(actor, "initialized", feature_count=len(normalized))
        return "", 204

    @app.post("/api/release-review/manage/features")
    @app.put("/api/release-review/manage/features/<feature_id>")
    def release_review_save_feature(feature_id=None):
        actor = require_manager()
        if feature_id == "overview":
            abort(404)
        body = request.get_json(silent=True)
        try:
            fields = feature_fields(body)
        except (ValueError, TypeError):
            return jsonify(error="Check the title, brief, product, dates, sort order, and publication status."), 400
        with lock:
            state = inventory()
            if feature_id:
                feature, _ = target(state, feature_id)
                if feature["revision"] != body.get("revision"):
                    return jsonify(error="This feature changed. Reload it before editing."), 409
            else:
                feature_id = uuid4().hex
                feature = state["features"][feature_id] = dict(id=feature_id, revision=0, video=None)
            feature.update(fields, revision=feature["revision"] + 1)
            save(state)
            audit(actor, "feature_saved", feature_id=feature_id, visibility=feature["visibility"])
            return jsonify(viewer_feature(feature, True))

    def replace_video(state, feature, video):
        if feature is not None:
            # A replacement is a different recording. Require an explicit
            # Public save for the new asset, even on an already public card.
            if feature["visibility"] == "public":
                feature["visibility"] = "published"
            feature.update(video=video, revision=feature["revision"] + 1)
        else:
            state["overview"] = video
        save(state)

    @app.delete("/api/release-review/manage/video/<feature_id>")
    def release_review_remove_video(feature_id):
        actor = require_manager()
        with lock:
            state = inventory()
            feature, video = target(state, feature_id)
            replace_video(state, feature, None)
            audit(actor, "video_removed", feature_id=feature_id, asset_id=video["id"] if video else None)
        return "", 204

    def upload_paths(upload_id):
        if not re.fullmatch("[a-f0-9]{32}", upload_id):
            abort(404)
        return staging / f"{upload_id}.json", staging / f"{upload_id}.part"

    def get_upload(upload_id, actor):
        metadata, path = upload_paths(upload_id)
        if not metadata.is_file() or not path.is_file():
            abort(404)
        record = json.loads(metadata.read_text(encoding="utf-8"))
        if record["actor"] != actor or time.time() - record["started"] > UPLOAD_TTL:
            abort(404)
        return record, metadata, path

    @app.post("/api/release-review/manage/uploads")
    def release_review_begin_upload():
        actor = require_manager()
        body = request.get_json(silent=True)
        if not isinstance(body, dict) or not isinstance(body.get("feature_id"), str):
            return jsonify(error="Choose a feature or the overview film."), 400
        size = body.get("bytes")
        if type(size) is not int or not 0 < size <= max_bytes:
            return jsonify(error=f"Choose an MP4 up to {max_bytes // (1024 * 1024)} MiB."), 400
        if not (storage_ready or disk_enabled()):
            abort(503, "Release Review video storage is awaiting configuration.")
        with lock:
            feature_id = body["feature_id"]
            feature, previous = target(inventory(), feature_id)
            staging.mkdir(parents=True, exist_ok=True)
            if disk_enabled() and shutil.disk_usage(staging).free < size:
                return jsonify(error="EPR storage has insufficient free space for this video."), 507
            for meta in staging.glob("*.json"):
                if time.time() - meta.stat().st_mtime > UPLOAD_TTL:
                    meta.with_suffix(".part").unlink(missing_ok=True)
                    meta.unlink(missing_ok=True)
            upload_id = uuid4().hex
            metadata, path = upload_paths(upload_id)
            save_private(metadata, dict(actor=actor, feature_id=feature_id, bytes=size, started=time.time(),
                                        previous=previous["id"] if previous else None,
                                        product=feature["product"] if feature else "Overview"))
            path.touch(exist_ok=False)
        return jsonify(id=upload_id), 201

    @app.post("/api/release-review/manage/media-capacity")
    def release_review_media_capacity():
        require_manager()
        body = request.get_json(silent=True)
        size = body.get("bytes") if isinstance(body, dict) else None
        if type(size) is not int or size < 0:
            return jsonify(error="Supply the total byte count for the selected recordings."), 400
        if disk_enabled() and shutil.disk_usage(directory).free < size:
            return jsonify(error="EPR storage has insufficient free space for this batch."), 507
        return "", 204

    @app.route("/api/release-review/manage/uploads/<upload_id>", methods=["GET", "PUT", "DELETE"])
    def release_review_upload(upload_id):
        actor = require_manager()
        with lock:
            record, metadata, path = get_upload(upload_id, actor)
            offset = path.stat().st_size
            if request.method == "DELETE":
                path.unlink()
                metadata.unlink()
                return "", 204
            if request.method == "PUT":
                if request.args.get("offset", type=int) != offset:
                    return jsonify(offset=offset, error="Upload offset changed. Resume from the reported offset."), 409
                length = request.content_length
                if not length or length > min(CHUNK_BYTES, record["bytes"] - offset):
                    return jsonify(error="Invalid upload chunk length."), 400
                chunk = request.get_data(cache=False)
                if len(chunk) != length:
                    return jsonify(error="Incomplete upload chunk."), 400
                with path.open("ab") as stream:
                    try:
                        stream.write(chunk)
                    except OSError:
                        stream.truncate(offset)
                        raise
                offset += length
        return jsonify(offset=offset)

    @app.post("/api/release-review/manage/uploads/<upload_id>/finish")
    def release_review_finish_upload(upload_id):
        actor = require_manager()
        from azure.core.exceptions import AzureError

        # The deployment uses one worker. Claim the completed file before doing expensive work outside the lock.
        with lock:
            record, metadata, path = get_upload(upload_id, actor)
            if path.stat().st_size != record["bytes"]:
                return jsonify(error="Finish uploading the MP4 before publishing it."), 409
            verifying = path.with_suffix(".mp4")
            path.rename(verifying)
        try:
            seconds = validate_video(verifying)
            if not seconds:
                raise ValueError("The video has no playable duration.")
            with verifying.open("rb") as stream:
                checksum = file_digest(stream, "sha256").hexdigest()
                stream.seek(0)
                video = dict(id=upload_id, bytes=record["bytes"], duration=seconds, sha256=checksum)
                if sharepoint_enabled:
                    item_id = sharepoint_media().upload(f"{record['product']}/{upload_id}.mp4", stream, record["bytes"])
                    video.update(provider="sharepoint", item_id=item_id)
                elif disk_enabled():
                    video["provider"] = "app_service"
                else:
                    from azure.storage.blob import ContentSettings

                    blob = f"videos/{upload_id}.mp4"
                    container().get_blob_client(blob).upload_blob(
                        stream, length=record["bytes"], content_settings=ContentSettings(content_type="video/mp4"),
                        metadata={"sha256": checksum},
                    )
                    video["blob"] = blob
            with lock:
                state = inventory()
                feature, old = target(state, record["feature_id"])
                if (old["id"] if old else None) != record["previous"]:
                    return jsonify(error="The active video changed during this upload. Reload before replacing it."), 409
                if video.get("provider") == "app_service":
                    verifying.rename(disk_media / f"{upload_id}.mp4")
                replace_video(state, feature, video)
                audit(actor, "video_published", feature_id=record["feature_id"], asset_id=upload_id)
            return jsonify(duration=seconds)
        except ValueError as exc:
            return jsonify(error=str(exc)), 422
        except (AzureError, SharePointMediaError) as exc:
            app.logger.warning("Release Review video upload failed (%s)", type(exc).__name__)
            return jsonify(error="The media library could not save the video. Retry the upload."), 503
        finally:
            with lock:
                verifying.unlink(missing_ok=True)
                metadata.unlink(missing_ok=True)
