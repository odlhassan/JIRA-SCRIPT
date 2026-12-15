"""Loopback-only fixture for the Release Review manager browser test."""
import json
import os
from pathlib import Path
import subprocess
import sys
import time
from unittest.mock import patch

from flask import Flask
from imageio_ffmpeg import get_ffmpeg_exe
from werkzeug.serving import make_server

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from epr_auth import OWNER_ACCOUNT_ID, register_epr_auth
from release_review import register_release_review


def serve(root):
    app = Flask(__name__, static_folder=None)
    data = root / "release-review"
    data.mkdir()
    (data / "media").mkdir()
    (data / "app-service-media.enabled").touch()
    rows = [
        ("f1", "OmniConnect", "Edge Device Status", "Inspect device health and connection history."),
        ("f2", "OmniConnect", "Change Data Capture for SAP, ODBC and Azure SQL", "Stream incremental database updates."),
        ("f3", "OmniChat", "Conversation History", "Search conversations across teams."),
        ("f4", "OmniDocs", "Document Version History", "Restore an earlier document version."),
    ]
    releases = {"f1": "2026-12-10", "f2": "2026-11-15", "f4": "2026-12-10"}
    seed = [
        dict(legacy_key=key, product=product, title=title, brief=brief,
             recorded_date_ranges=[["2026-12-16"]] if key == "f4" else [["2026-10-07", "2026-10-09"]],
             release_date=releases.get(key))
        for key, product, title, brief in rows
    ]
    (data / "seed.json").write_text(json.dumps(seed), encoding="utf-8")
    oauth = root / "jira_oauth_tokens"
    oauth.mkdir()
    sid = "a" * 64
    (oauth / (sid + ".json")).write_text(json.dumps(dict(
        session_expires_at=time.time() + 86400, epr_signed_at=time.time(),
        epr_identity=dict(account_id=OWNER_ACCOUNT_ID, display_name="Release Review test owner"),
    )), encoding="utf-8")

    # Clear backend configuration so this fixture can only write to its temporary directory.
    with patch.dict(os.environ, EPR_AUTH_ENABLED="1", EPR_RELEASE_REVIEW_DATA_DIR=str(data),
                    EPR_RELEASE_REVIEW_BLOB_URL="", EPR_RELEASE_REVIEW_SHAREPOINT_DRIVE_ID="",
                    EPR_RELEASE_REVIEW_LOCAL_PREVIEW="", EPR_RELEASE_REVIEW_LOCAL_MANAGED=""):
        register_epr_auth(app, oauth, set())
        register_release_review(app, data)

    video = root / "demo.mp4"
    subprocess.run([get_ffmpeg_exe(), "-hide_banner", "-loglevel", "error", "-f", "lavfi",
                    "-i", "color=c=teal:s=320x180:r=24", "-t", "1", "-c:v", "libx264",
                    "-pix_fmt", "yuv420p", "-movflags", "+faststart", str(video)], check=True)
    with make_server("127.0.0.1", 0, app) as server:
        print(json.dumps(dict(url=f"http://127.0.0.1:{server.server_port}", sid=sid, video=str(video))), flush=True)
        server.serve_forever()


if __name__ == "__main__":
    serve(Path(sys.argv[1]))
