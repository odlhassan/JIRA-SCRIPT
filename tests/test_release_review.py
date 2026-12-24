from datetime import date
from io import BytesIO
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import time
import unittest
from unittest.mock import Mock, patch

from flask import Flask

from epr_auth import OWNER_ACCOUNT_ID, register_epr_auth
from release_review import register_release_review, validate_video
from release_review_sharepoint import FRAGMENT_BYTES, SharePointMedia, SharePointMediaError

API = "/api/release-review"
ADMIN = API + "/manage"
ORIGIN = {"Origin": "http://localhost"}


class ReleaseReviewTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        env = patch.dict(os.environ, EPR_AUTH_ENABLED="1", EPR_RELEASE_REVIEW_DATA_DIR=str(self.root / "data"),
                         EPR_RELEASE_REVIEW_BLOB_URL="https://test.blob.core.windows.net",
                         EPR_RELEASE_REVIEW_CONTAINER="private")
        env.start()
        self.addCleanup(env.stop)
        data = self.root / "data"
        data.mkdir()
        self.seed = [
            {"legacy_key": "sample-1", "product": "OmniConnect", "title": "Sample feature",
             "brief": "Example brief.", "recorded_date_ranges": [["2026-10-27"], ["2026-11-12"]]},
            {"legacy_key": "sample-2", "product": "OmniChat", "title": "Undated feature",
             "brief": "Another example brief.", "recorded_date_ranges": []},
        ]
        (data / "seed.json").write_text(json.dumps(self.seed), encoding="utf8")
        app = Flask(__name__, static_folder=None)
        app.testing = True
        self.oauth = self.root / "oauth"
        self.oauth.mkdir()
        register_epr_auth(app, self.oauth, set())
        register_release_review(app, self.root / "data")
        self.client = app.test_client()

    def login(self, account=OWNER_ACCOUNT_ID, role="admin"):
        sid = "a" * 64
        (self.oauth / (sid + ".json")).write_text(json.dumps({
            "session_expires_at": time.time() + 86400,
            "epr_signed_at": time.time(),
            "epr_identity": {"account_id": account, "display_name": account},
        }), encoding="utf8")
        directory = self.root / "epr_access"
        directory.mkdir(exist_ok=True)
        (directory / "users.json").write_text(json.dumps({
            account: {"display_name": account, "role": role, "active": True, "approved": True}
        }), encoding="utf8")
        self.client.set_cookie("epr_jira_session", sid)

    def test_authorization_for_anonymous_member_admin_and_owner(self):
        media = API + "/media/overview/0"
        with self.client.get("/release-review") as response:
            self.assertEqual(response.status_code, 200)
        public = self.client.get(API).json
        self.assertEqual(public["features"], [])
        self.assertFalse(public["can_manage"])
        self.assertIsNone(public["overview_url"])
        for endpoint in ("/", "/settings", "/release-review/manage", "/release-review-assets/manage.js", "/release-review-assets/poster.jpg"):
            self.assertEqual(self.client.get(endpoint).status_code, 302)
        self.assertEqual(self.client.get(ADMIN).status_code, 401)
        self.assertEqual(self.client.post(ADMIN + "/features", json={}, headers=ORIGIN).status_code, 401)
        self.assertEqual(self.client.get(media).status_code, 401)
        for account, role in (("member", "member"), ("admin", "admin")):
            self.login(account, role)
            with self.client.get("/release-review") as response:
                self.assertEqual(response.status_code, 200)
            self.assertEqual(self.client.get(media).status_code, 404)
            self.assertEqual(self.client.get("/release-review/manage").status_code, 403)
            self.assertEqual(self.client.post(ADMIN + "/uploads", json={}, headers=ORIGIN).status_code, 403)
            self.assertEqual(self.client.post(ADMIN + "/uploads/a/finish", headers=ORIGIN).status_code, 403)
            self.assertEqual(self.client.delete(ADMIN + "/video/overview", headers=ORIGIN).status_code, 403)
            self.assertEqual(self.client.get(ADMIN + "/media/overview/123").status_code, 403)
        self.login()
        with self.client.get("/release-review/manage") as response:
            self.assertEqual(response.status_code, 200)
            self.assertTrue(response.cache_control.private)
            self.assertTrue(response.cache_control.no_store)
        self.assertEqual(self.client.post(ADMIN + "/features", json={}).status_code, 403)

    def test_public_theme_uses_gateway_assets(self):
        for slug in ("fintech-fuel", "omnichat", "omnidocs", "omniconnect", "omniprocess", "digital-log"):
            with self.client.get("/product-releases/" + slug) as page:
                self.assertIn(b"Product <span>Releases</span>", page.data)
                self.assertNotIn(b"preview.js", page.data)
        for name, marker in (("review.css", b"data:image/png;base64,"), ("review.js", b"sea-burst")):
            url = "/release-review-assets/" + name
            with self.client.get(url) as response:
                self.assertIn(marker, response.data)
                self.assertEqual(self.client.get(url, headers={"If-None-Match":response.headers["ETag"]}).status_code, 304)

    def test_product_releases_uses_shared_viewer_and_validates_product_slug(self):
        for path, title, product in (
            ("/release-review", "R&amp;D Release Review", None),
            ("/product-releases", "Product Releases", ""),
            ("/product-releases/fintech-fuel", "Product Releases", "Fintech Fuel"),
        ):
            with self.client.get(path) as response:
                self.assertEqual(response.status_code, 200)
                self.assertIn(f"<title>{title}</title>", response.get_data(as_text=True))
                if product is not None:
                    self.assertIn(f'data-product="{product}"', response.get_data(as_text=True))
                self.assertNotIn(b'EPR home', response.data)
        self.assertEqual(self.client.get("/product-releases/unknown").status_code, 404)
        self.assertEqual(self.client.get(ADMIN).status_code, 401)

    def test_interactive_charts_date_backfill_preserves_the_recording_and_admin_edits(self):
        feature_id = "5fc33ecd38694f568a27bee72aeaf096"
        asset_id = "a" * 32
        path = self.root / "data" / "inventory.json"
        path.write_text(json.dumps({"overview": None, "features": {feature_id: {
            "id": feature_id, "title": "Interactive Charts", "brief": "Existing demo.",
            "product": "OmniChat", "visibility": "public", "sort": 10, "revision": 3,
            "recorded_date_ranges": [], "video": {"id": asset_id},
        }}}), encoding="utf8")

        dated_path = "/product-releases/omnichat/2026-12-10"
        self.assertEqual(self.client.get(dated_path).status_code, 200)
        row = self.client.get(API).json["features"][0]
        self.assertEqual(row["release_date"], "2026-12-10")
        self.assertEqual(row["video_url"], f"{API}/media/{feature_id}/{asset_id}")
        self.login()
        stored = next(row for row in self.client.get(ADMIN).json["features"] if row["id"] == feature_id)
        self.assertEqual(stored["revision"], 4)
        self.assertEqual(stored["visibility"], "public")
        self.assertEqual(self.client.put(ADMIN + "/features/" + feature_id,
                                         json=dict(stored, release_date=""), headers=ORIGIN).status_code, 200)
        self.assertEqual(self.client.get(dated_path).status_code, 404)

    def test_dated_release_follows_the_feature_release_date_and_visibility(self):
        dated_path = "/product-releases/omnichat/2026-12-10"
        self.login()
        row = next(row for row in self.client.get(ADMIN).json["features"] if row["product"] == "OmniChat")
        url = ADMIN + "/features/" + row["id"]
        self.assertIsNone(row["release_date"])
        self.assertEqual(self.client.get(dated_path).status_code, 404)
        self.assertEqual(self.client.put(url, json=dict(row, release_date="2026-02-30"), headers=ORIGIN).status_code, 400)
        saved = self.client.put(url, json=dict(row, release_date="2026-12-10"), headers=ORIGIN).json
        self.assertEqual(saved["release_date"], "2026-12-10")
        with self.client.get(dated_path) as page:
            self.assertEqual(page.status_code, 200)
            self.assertIn(b'data-release-date="2026-12-10"', page.data)
        self.assertEqual(self.client.get("/product-releases/omniconnect/2026-12-10").status_code, 404)
        self.client.delete_cookie("epr_jira_session")
        self.assertEqual(self.client.get(dated_path).status_code, 404)

        self.login()
        saved.pop("release_date")  # Older clients update other fields without sending the release date.
        published = self.client.put(url, json=dict(saved, visibility="public"), headers=ORIGIN).json
        self.assertEqual(published["release_date"], "2026-12-10")
        self.client.delete_cookie("epr_jira_session")
        self.assertEqual(self.client.get(dated_path).status_code, 200)
        self.assertEqual(self.client.get(API).json["features"][0]["release_date"], "2026-12-10")
        self.login()
        self.assertEqual(self.client.put(url, json=dict(published, release_date=""), headers=ORIGIN).status_code, 200)
        self.assertEqual(self.client.get(dated_path).status_code, 404)

    def test_product_logos_are_served_to_anonymous_visitors(self):
        for name in ("logo-digital-log.png", "logo-fintech-fuel.png", "logo-omnichat.png", "logo-omniconnect.png", "logo-octopus-digital.png"):
            with self.client.get("/release-review-assets/" + name) as response:
                self.assertEqual((response.status_code, response.mimetype), (200, "image/png"), name)
                self.assertTrue(response.data.startswith(b"\x89PNG"), name)
        self.assertEqual(self.client.get("/release-review-assets/logo-omnidocs.png").status_code, 302)

    def test_anonymous_inventory_and_ranges_only_for_explicitly_public_asset(self):
        self.login()
        admin = self.client.get(ADMIN).json["features"]
        selected = next(row for row in admin if row["product"] == "OmniChat")
        private = next(row for row in admin if row["product"] == "OmniConnect")
        self.assertEqual(self.client.put(ADMIN + "/features/" + selected["id"],
                         json=dict(selected, visibility="public"), headers=ORIGIN).status_code, 200)
        p = self.root / "data" / "inventory.json"
        state = json.loads(p.read_text(encoding="utf8"))
        media_dir = p.parent / "media"
        media_dir.mkdir()
        for item, asset_id in ((selected, "1" * 32), (private, "2" * 32)):
            payload = b"0123456789"
            state["features"][item["id"]]["video"] = {
                "id": asset_id, "provider": "app_service", "bytes": len(payload),
            }
            (media_dir / (asset_id + ".mp4")).write_bytes(payload)
        p.write_text(json.dumps(state), encoding="utf8")

        self.assertTrue(self.client.get(API).json["can_manage"])
        self.assertEqual(len(self.client.get(API).json["features"]), 2)
        self.client.delete_cookie("epr_jira_session")
        page = self.client.get(API).json
        self.assertTrue(page["public_view"])
        self.assertFalse(page["can_manage"])
        self.assertEqual(page["products"], ["OmniChat"])
        self.assertEqual([row["id"] for row in page["features"]], [selected["id"]])
        public_video = page["features"][0]["video_url"]
        with self.client.get(public_video, headers={"Range": "bytes=3-6"}) as result:
            self.assertEqual((result.status_code, result.data, result.mimetype), (206, b"3456", "video/mp4"))
        with self.client.head(public_video) as result:
            self.assertEqual(result.status_code, 200)
        private_video = f"{API}/media/{private['id']}/{'2' * 32}"
        self.assertEqual(self.client.get(private_video).status_code, 404)

        # Revoking publication must also revoke the previously visible media URL.
        self.login()
        selected = next(row for row in self.client.get(ADMIN).json["features"] if row["id"] == selected["id"])
        self.assertEqual(self.client.put(ADMIN + "/features/" + selected["id"],
                         json=dict(selected, visibility="published"), headers=ORIGIN).status_code, 200)
        self.client.delete_cookie("epr_jira_session")
        self.assertEqual(self.client.get(public_video).status_code, 404)
        self.assertEqual(self.client.get(API).json["features"], [])

    def test_showcase_exposes_published_review_and_media_without_a_session(self):
        self.login()
        admin = self.client.get(ADMIN).json["features"]
        published, draft = admin
        self.assertEqual(self.client.put(ADMIN + "/features/" + draft["id"],
                         json=dict(draft, visibility="draft"), headers=ORIGIN).status_code, 200)

        inventory_path = self.root / "data" / "inventory.json"
        state = json.loads(inventory_path.read_text(encoding="utf8"))
        media_dir = inventory_path.parent / "media"
        media_dir.mkdir()
        for feature_id, record, asset_id in (
            (published["id"], state["features"][published["id"]], "1" * 32),
            (draft["id"], state["features"][draft["id"]], "2" * 32),
            ("overview", state, "3" * 32),
        ):
            record["overview" if feature_id == "overview" else "video"] = {
                "id": asset_id, "provider": "app_service", "bytes": 10, "duration": 138.5,
            }
            (media_dir / (asset_id + ".mp4")).write_bytes(b"0123456789")
        inventory_path.write_text(json.dumps(state), encoding="utf8")
        (inventory_path.parent / "poster.jpg").write_bytes(b"test poster")
        self.client.delete_cookie("epr_jira_session")

        showcase = self.client.get(API + "/showcase").json
        self.assertIn("OmniProcess", showcase["products"])
        self.assertFalse(showcase["can_manage"])
        self.assertEqual(showcase["overview_duration"], 138.5)
        self.assertEqual([row["id"] for row in showcase["features"]], [published["id"]])
        watch_url = f"/release-review/watch/{published['id']}"
        watch = self.client.get(watch_url)
        self.assertEqual(watch.status_code, 200)
        self.assertIn(b"<video controls", watch.data)
        self.assertIn(showcase["features"][0]["video_url"].encode(), watch.data)
        self.assertNotIn(b'id="inventory"', watch.data)
        self.assertIn("no-store", watch.headers["Cache-Control"])
        self.assertEqual(self.client.get(f"/release-review/watch/{draft['id']}").status_code, 404)
        for url in (showcase["features"][0]["video_url"], showcase["overview_url"]):
            with self.client.get(url, headers={"Range": "bytes=3-6"}) as response:
                self.assertEqual((response.status_code, response.data, response.mimetype), (206, b"3456", "video/mp4"))
        self.assertEqual(self.client.get(f"{API}/showcase/media/{draft['id']}/{'2' * 32}").status_code, 404)
        self.assertEqual(self.client.get(f"{API}/showcase/media/{published['id']}/{'4' * 32}").status_code, 404)
        with self.client.get("/release-review-assets/showcase-poster.jpg") as response:
            self.assertEqual((response.status_code, response.data), (200, b"test poster"))
        self.assertEqual(self.client.get(API).json["features"], [])
        self.assertEqual(self.client.get(ADMIN).status_code, 401)
        self.login()
        self.assertEqual(self.client.put(ADMIN + "/features/" + published["id"],
                         json=dict(published, visibility="archived"), headers=ORIGIN).status_code, 200)
        self.client.delete_cookie("epr_jira_session")
        self.assertEqual(self.client.get(API + "/showcase").json["features"], [])
        self.assertEqual(self.client.get(showcase["features"][0]["video_url"]).status_code, 404)
        self.assertEqual(self.client.get(watch_url).status_code, 404)

    def test_seed_is_idempotent_and_archive_is_private(self):
        self.login()
        before = self.client.get(API).json["features"]
        self.assertEqual(len(before), 2)
        self.assertEqual(len({f["id"] for f in before}), 2)
        for feature in before:
            for interval in feature["recorded_date_ranges"]:
                self.assertIn(len(interval), (1, 2))
                self.assertEqual([date.fromisoformat(value).isoformat() for value in interval], interval)
        sample = [f for f in before if f["title"] == "Sample feature"]
        self.assertEqual(len(sample), 1)
        self.assertEqual(sample[0]["recorded_date_ranges"], [["2026-10-27"], ["2026-11-12"]])
        self.assertNotIn("legacy_key", sample[0])
        feature = self.client.get(ADMIN).json["features"][0]
        feature.update(brief="Revised by EPR", visibility="archived")
        endpoint = ADMIN + "/features/" + feature["id"]
        self.assertEqual(self.client.put(endpoint, json=feature, headers=ORIGIN).status_code, 200)
        self.assertEqual(self.client.put(endpoint, json=feature, headers=ORIGIN).status_code, 409)
        self.assertEqual(len(self.client.get(API).json["features"]), 1)
        restored = self.client.get(ADMIN).json["features"][0]
        self.assertEqual(restored["brief"], "Revised by EPR")
        self.assertEqual(restored["visibility"], "archived")

    def test_create_feature_and_validate_date_range(self):
        self.login()
        data = {"title": "Release test", "brief": "A new feature brief", "sort": 1000,
                "product": "OmniChat", "visibility": "draft", "recorded_date_ranges": [["2026-11-09", "2026-11-07"]]}
        self.assertEqual(self.client.post(ADMIN + "/features", json=data, headers=ORIGIN).status_code, 400)
        data["recorded_date_ranges"] = [["2026-11-07", "2026-11-09"]]
        row = self.client.post(ADMIN + "/features", json=data, headers=ORIGIN).json
        self.assertNotIn(row["id"], {feature["id"] for feature in self.client.get(API).json["features"]})
        row["visibility"] = "published"
        self.assertEqual(self.client.put(ADMIN + "/features/" + row["id"], json=row, headers=ORIGIN).status_code, 200)
        self.assertIn(row["id"], {feature["id"] for feature in self.client.get(API).json["features"]})

    def test_resumable_upload_range_atomic_replace_and_remove(self):
        self.login()
        feature = self.client.get(ADMIN).json["features"][0]
        target = feature["id"]
        remote = {}
        client = Mock()

        def blob_client(name):
            result = Mock()
            result.upload_blob.side_effect = lambda stream, **_: remote.update({name: stream.read()})
            result.download_blob.side_effect = lambda offset, length: Mock(chunks=lambda: iter([remote[name][offset:offset+length]]))
            return result

        client.get_blob_client.side_effect = blob_client

        def upload(payload):
            response = self.client.post(ADMIN + "/uploads", json={"feature_id": target, "bytes": len(payload)}, headers=ORIGIN)
            self.assertEqual(response.status_code, 201)
            endpoint = ADMIN + "/uploads/" + response.json["id"]
            self.assertEqual(self.client.put(endpoint + "?offset=0", data=payload[:2], headers=ORIGIN).json["offset"], 2)
            retry = self.client.put(endpoint + "?offset=0", data=payload[:2], headers=ORIGIN)
            self.assertEqual((retry.status_code, retry.json["offset"]), (409, 2))
            self.assertEqual(self.client.get(endpoint).json["offset"], 2)
            self.assertEqual(self.client.put(endpoint + "?offset=2", data=payload[2:], headers=ORIGIN).json["offset"], len(payload))
            return endpoint + "/finish"

        with patch("azure.storage.blob.ContainerClient", return_value=client), patch("azure.identity.ManagedIdentityCredential"):
            with patch("release_review.validate_video", return_value=12.5):
                self.assertEqual(self.client.post(upload(b"0123456789"), headers=ORIGIN).status_code, 200)
            prior_url = self.client.get(API).json["features"][0]["video_url"]
            approved = self.client.get(ADMIN).json["features"][0]
            self.assertEqual(self.client.put(ADMIN + "/features/" + target,
                             json=dict(approved, visibility="public"), headers=ORIGIN).status_code, 200)
            response = self.client.get(prior_url, headers={"Range": "bytes=3-6"})
            self.assertEqual((response.status_code, response.data, response.mimetype), (206, b"3456", "video/mp4"))
            self.assertEqual(response.headers["Content-Range"], "bytes 3-6/10")
            self.assertEqual(self.client.get(prior_url, headers={"Range": "bytes=90-100"}).status_code, 416)
            with patch("release_review.validate_video", side_effect=ValueError("Unplayable MP4")):
                self.assertEqual(self.client.post(upload(b"bad bytes"), headers=ORIGIN).status_code, 422)
            self.assertEqual(self.client.get(prior_url).status_code, 200)
            with patch("release_review.validate_video", return_value=21.5):
                self.assertEqual(self.client.post(upload(b"9876543210"), headers=ORIGIN).status_code, 200)
            new_url = self.client.get(API).json["features"][0]["video_url"]
            self.assertEqual(self.client.get(ADMIN).json["features"][0]["visibility"], "published")
            self.assertEqual(self.client.get(prior_url).status_code, 404)
            self.assertEqual(self.client.get(new_url).data, b"9876543210")
            self.assertEqual(self.client.delete(ADMIN + "/video/" + target, headers=ORIGIN).status_code, 204)
            self.assertNotIn("video_url", self.client.get(API).json["features"][0])
            self.assertEqual(self.client.get(new_url).status_code, 404)
        audit = (self.root / "epr_access" / "audit.jsonl").read_text(encoding="utf8")
        self.assertEqual(audit.count("release_review_video_published"), 2)
        self.assertIn("release_review_video_removed", audit)

    def test_approved_sharepoint_manifest_imports_once_and_keeps_links_private(self):
        self.login()
        (self.root / "data" / "approved-managed-media.json").write_text(json.dumps({
            "sample-1": {"path": "OmniConnect/sample.mp4", "bytes": 10, "sha256": "fixture"},
        }), encoding="utf8")
        with patch.dict(os.environ, EPR_RELEASE_REVIEW_SHAREPOINT_DRIVE_ID="drive-id",
                        EPR_RELEASE_REVIEW_SHAREPOINT_FOLDER="Announcements/managed_folder"):
            app = Flask(__name__, static_folder=None)
            app.testing = True
            register_epr_auth(app, self.oauth, set())
            register_release_review(app, self.root / "data")
        client = app.test_client()
        client.set_cookie("epr_jira_session", "a" * 64)
        row = client.get(API).json["features"][0]
        self.assertNotIn("sample.mp4", json.dumps(row))
        upstream = Mock()
        upstream.iter_content.return_value = iter([b"3456"])
        with patch.object(SharePointMedia, "download", return_value=upstream) as download:
            with client.get(row["video_url"], headers={"Range": "bytes=3-6"}) as response:
                self.assertEqual((response.status_code, response.data), (206, b"3456"))
            self.assertEqual(download.call_args.args[1:], (3, 7))
            upstream.close.assert_called_once()
        self.assertEqual(client.delete(ADMIN + "/video/" + row["id"], headers=ORIGIN).status_code, 204)
        self.assertNotIn("video_url", client.get(API).json["features"][0])

    def test_private_bootstrap_and_app_service_range_playback(self):
        from PIL import Image

        self.login()
        data = self.root / "data"
        (data / "seed.json").unlink()
        with patch.dict(os.environ, EPR_RELEASE_REVIEW_BLOB_URL="", EPR_RELEASE_REVIEW_CONTAINER=""):
            app = Flask(__name__, static_folder=None)
            app.testing = True
            register_epr_auth(app, self.oauth, set())
            register_release_review(app, data)
        client = app.test_client()
        client.set_cookie("epr_jira_session", "a" * 64)
        self.assertTrue(client.get(ADMIN).json["needs_bootstrap"])
        self.assertEqual(client.get(API).status_code, 503)
        poster = BytesIO()
        Image.new("RGB", (4, 4)).save(poster, "JPEG")
        poster.seek(0)
        seed = [dict(self.seed[0], legacy_key="f1")]
        response = client.post(ADMIN + "/bootstrap", data={
            "seed": (BytesIO(json.dumps(seed).encode()), "seed.json"),
            "poster": (poster, "poster.jpg"),
        }, headers=ORIGIN)
        self.assertEqual(response.status_code, 204)
        self.assertEqual(client.post(ADMIN + "/media-capacity", json={"bytes": 10}, headers=ORIGIN).status_code, 204)
        row = client.get(ADMIN).json["features"][0]
        start = client.post(ADMIN + "/uploads", json={"feature_id": row["id"], "bytes": 10}, headers=ORIGIN)
        path = ADMIN + "/uploads/" + start.json["id"]
        client.put(path + "?offset=0", data=b"0123456789", headers=ORIGIN)
        with patch("release_review.validate_video", return_value=12.5):
            self.assertEqual(client.post(path + "/finish", headers=ORIGIN).status_code, 200)
        url = client.get(API).json["features"][0]["video_url"]
        with client.get(url, headers={"Range": "bytes=3-5"}) as response:
            self.assertEqual((response.status_code, response.data, response.mimetype), (206, b"345", "video/mp4"))
        self.assertTrue((data / "media" / (start.json["id"] + ".mp4")).exists())
        self.assertEqual(client.delete(ADMIN + "/video/" + row["id"], headers=ORIGIN).status_code, 204)
        self.assertEqual(client.get(url).status_code, 404)

    def test_invalid_file_is_rejected_before_decoding(self):
        fake = self.root / "fake.mp4"
        fake.write_bytes(b"Not an MP4")
        with self.assertRaisesRegex(ValueError, "Choose an MP4"):
            validate_video(fake)


if __name__ == "__main__":
    unittest.main()
