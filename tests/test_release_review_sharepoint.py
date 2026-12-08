from io import BytesIO
import unittest
from unittest.mock import Mock, patch

from release_review_sharepoint import FRAGMENT_BYTES, SharePointMedia, SharePointMediaError


class SharePointMediaTests(unittest.TestCase):
    def setUp(self):
        self.media = SharePointMedia("drive", "18 - Announcements/managed_folder", Mock())

    def test_reads_expected_byte_range_from_private_download_url(self):
        video = {"path": "OmniChat/Full Demo.mp4", "bytes": 20}
        upstream = Mock(status_code=206, headers={"Content-Range": "bytes 7-12/20"})
        address = "https://example.sharepoint.com/download?temporary=fixture"
        with patch.object(self.media, "graph", return_value={"size": 20, "@microsoft.graph.downloadUrl": address}) as graph:
            with patch("release_review_sharepoint.requests.get", return_value=upstream) as get:
                self.assertIs(self.media.download(video, 7, 13), upstream)
            self.assertIn("/managed_folder/OmniChat/Full%20Demo.mp4", graph.call_args.args[1])
            self.assertEqual(get.call_args.kwargs["headers"], {"Range": "bytes=7-12", "Accept-Encoding": "identity"})

    def test_rejects_full_response_to_partial_range(self):
        video = {"item_id": "id", "bytes": 20}
        upstream = Mock(status_code=200)
        with patch.object(self.media, "graph", return_value={"size": 20, "@microsoft.graph.downloadUrl": "https://example.test/media"}):
            with patch("release_review_sharepoint.requests.get", return_value=upstream):
                with self.assertRaises(SharePointMediaError):
                    self.media.download(video, 7, 13)
        upstream.close.assert_called_once()

    def test_upload_finalizes_in_graph_compatible_fragments(self):
        size = FRAGMENT_BYTES + 5
        first = Mock(status_code=202)
        final = Mock(status_code=201)
        final.json.return_value = {"id": "video-id", "size": size}
        first.__enter__ = Mock(return_value=first)
        first.__exit__ = Mock(return_value=False)
        final.__enter__ = Mock(return_value=final)
        final.__exit__ = Mock(return_value=False)
        with patch.object(self.media, "graph", return_value={"uploadUrl": "https://example.test/upload"}) as graph:
            with patch("release_review_sharepoint.requests.put", side_effect=[first, final]) as put:
                self.assertEqual(self.media.upload("OmniChat/new.mp4", BytesIO(b"0" * size), size), "video-id")
            self.assertTrue(graph.call_args.args[1].endswith("/OmniChat/new.mp4:/createUploadSession"))
            ranges = [call.kwargs["headers"]["Content-Range"] for call in put.call_args_list]
            self.assertEqual(ranges, [f"bytes 0-{FRAGMENT_BYTES-1}/{size}", f"bytes {FRAGMENT_BYTES}-{size-1}/{size}"])


if __name__ == "__main__":
    unittest.main()
