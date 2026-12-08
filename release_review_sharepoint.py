"""Private SharePoint document-library media via Microsoft Graph."""
from urllib.parse import quote, urlsplit

import requests

GRAPH = "https://graph.microsoft.com/v1.0"
SCOPE = "https://graph.microsoft.com/.default"
FRAGMENT_BYTES = 10 * 1024 * 1024  # A multiple of Graph's 320 KiB unit.


class SharePointMediaError(Exception):
    pass


class SharePointMedia:
    def __init__(self, drive_id, folder, credential):
        self.drive = f"{GRAPH}/drives/{quote(drive_id, safe='')}"
        self.folder = folder.strip("/")
        self.credential = credential

    def item_path(self, path):
        parts = [*self.folder.split("/"), *path.split("/")]
        if any(not part or part in (".", "..") or "\\" in part for part in parts):
            raise SharePointMediaError("Invalid managed media path.")
        return f"{self.drive}/root:/{'/'.join(quote(part, safe='') for part in parts)}"

    def graph(self, method, endpoint, **kwargs):
        from azure.core.exceptions import AzureError

        try:
            headers = {"Authorization": f"Bearer {self.credential.get_token(SCOPE).token}"}
            response = requests.request(method, endpoint, headers=headers, timeout=(10, 30),
                                        allow_redirects=False, **kwargs)
            if not 200 <= response.status_code < 300:
                raise SharePointMediaError(f"Microsoft Graph rejected the request ({response.status_code}).")
            return response.json()
        except (requests.RequestException, AzureError, ValueError) as exc:
            raise SharePointMediaError("Microsoft Graph is unavailable.") from exc

    @staticmethod
    def transfer_url(url):
        if not isinstance(url, str) or urlsplit(url).scheme != "https" or not urlsplit(url).hostname:
            raise SharePointMediaError("Microsoft Graph returned an invalid transfer URL.")
        return url

    def download(self, video, start, end):
        if "item_id" in video:
            endpoint = f"{self.drive}/items/{quote(video['item_id'], safe='')}"
        else:
            endpoint = self.item_path(video["path"])
        item = self.graph("GET", endpoint, params={"$select": "size,@microsoft.graph.downloadUrl"})
        if item.get("size") != video["bytes"]:
            raise SharePointMediaError("SharePoint recording size changed.")
        url = self.transfer_url(item.get("@microsoft.graph.downloadUrl"))
        expected_range = f"bytes {start}-{end - 1}/{video['bytes']}"
        try:
            response = requests.get(url, headers={"Range": f"bytes={start}-{end - 1}", "Accept-Encoding": "identity"},
                                    stream=True, timeout=(10, 30))
        except requests.RequestException as exc:
            raise SharePointMediaError("SharePoint video is unavailable.") from exc
        valid_range = response.status_code == 206 and response.headers.get("Content-Range") == expected_range
        full_file = response.status_code == 200 and start == 0 and end == video["bytes"]
        if not valid_range and not full_file:
            response.close()
            raise SharePointMediaError("SharePoint did not return the requested byte range.")
        return response

    def upload(self, path, stream, length):
        endpoint = self.item_path(path) + ":/createUploadSession"
        session = self.graph("POST", endpoint, json={"item": {"@microsoft.graph.conflictBehavior": "fail"}})
        url = self.transfer_url(session.get("uploadUrl"))
        offset = 0
        try:
            while offset < length:
                fragment = stream.read(min(FRAGMENT_BYTES, length - offset))
                if not fragment:
                    raise SharePointMediaError("The staged video is incomplete.")
                end = offset + len(fragment)
                headers = {"Content-Length": str(len(fragment)), "Content-Range": f"bytes {offset}-{end-1}/{length}"}
                with requests.put(url, data=fragment, headers=headers, timeout=(10, 45), allow_redirects=False) as response:
                    if response.status_code == 202 and end < length:
                        offset = end
                        continue
                    if response.status_code in (200, 201) and end == length:
                        result = response.json()
                        if result.get("size") == length and isinstance(result.get("id"), str):
                            return result["id"]
                    raise SharePointMediaError(f"SharePoint rejected the video upload ({response.status_code}).")
        except (requests.RequestException, ValueError) as exc:
            raise SharePointMediaError("SharePoint video upload failed.") from exc
        raise SharePointMediaError("SharePoint did not finalize the upload.")
