from unittest import TestCase
from unittest.mock import Mock, patch

from deploy.product_releases_gateway.gateway import EPR_ORIGIN, create_app


MEDIA = "/api/release-review/media/" + "a" * 32 + "/" + "b" * 32


class ProductReleasesGatewayTests(TestCase):
    def setUp(self):
        self.client = create_app().test_client()

    @patch("deploy.product_releases_gateway.gateway.requests.request")
    def test_maps_product_and_never_forwards_browser_credentials(self, upstream):
        upstream.return_value = self.response(200, b"Product Releases")
        self.client.set_cookie("epr_jira_session", "internal")
        with self.client.get("/fintech-fuel?ignored=1", headers={"Authorization": "Bearer example"}) as response:
            self.assertEqual(response.data, b"Product Releases")
            self.assertNotIn("Set-Cookie", response.headers)
        upstream.assert_called_once_with("GET", EPR_ORIGIN + "/product-releases/fintech-fuel",
                                         headers={"Accept-Encoding": "identity"}, stream=True,
                                         timeout=(5, 30), allow_redirects=False)
        upstream.return_value.close.assert_called_once()

    @patch("deploy.product_releases_gateway.gateway.requests.request")
    def test_forwards_product_date_and_rejects_other_two_segment_paths(self, upstream):
        upstream.return_value = self.response(200, b"OmniChat release")
        with self.client.get("/omnichat/2026-12-10") as response:
            self.assertEqual(response.data, b"OmniChat release")
        self.assertEqual(upstream.call_args.args[1], EPR_ORIGIN + "/product-releases/omnichat/2026-12-10")
        self.assertEqual(self.client.get("/omnichat/latest").status_code, 404)
        upstream.assert_called_once()

    @patch("deploy.product_releases_gateway.gateway.requests.request")
    def test_streams_range_and_supports_head(self, upstream):
        result = self.response(206, b"demo")
        result.headers.update({"Content-Range": "bytes 3-6/10", "Content-Length": "4",
                               "Content-Type": "video/mp4"})
        upstream.return_value = result
        with self.client.get(MEDIA, headers={"Range": "bytes=3-6"}) as response:
            self.assertEqual(response.status_code, 206)
            self.assertEqual(response.data, b"demo")
            self.assertEqual(response.headers["Content-Range"], "bytes 3-6/10")
        self.assertEqual(upstream.call_args.kwargs["headers"]["Range"], "bytes=3-6")
        result.raw.stream.reset_mock()
        with self.client.head(MEDIA, headers={"Range": "bytes=3-6"}) as response:
            self.assertEqual(response.status_code, 206)
            self.assertEqual(response.headers["Content-Length"], "4")
            self.assertEqual(response.data, b"")
        result.raw.stream.assert_not_called()

    @patch("deploy.product_releases_gateway.gateway.requests.request")
    def test_management_and_internal_media_are_not_proxied(self, upstream):
        paths = ("/release-review/manage", "/api/release-review/manage",
                 "/release-review-assets/poster.jpg", "/release-review-assets/manage.js",
                 "/release-review-assets/showcase-poster.jpg", "/api/release-review/showcase",
                 MEDIA.replace("/media/", "/showcase/media/"),
                 "/api/release-review/media/overview/" + "b" * 32)
        for path in paths:
            self.assertEqual(self.client.get(path).status_code, 404)
        self.assertEqual(self.client.post("/api/release-review").status_code, 405)
        upstream.assert_not_called()

    @staticmethod
    def response(status, body):
        result = Mock(status_code=status, headers={"Set-Cookie": "private=value"})
        result.raw.stream.return_value = iter([body])
        return result
