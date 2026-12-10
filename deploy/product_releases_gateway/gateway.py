"""Read-only App Service gateway for the public EPR Product Releases viewer."""

import re

from flask import Flask, Response, abort, redirect, request
import requests


EPR_ORIGIN = "https://epreporting.azurewebsites.net"
MEDIA_PATH = re.compile(r"/api/release-review/media/[a-f0-9]{32}/[a-f0-9]{32}")
RESPONSE_HEADERS = {
    "Accept-Ranges", "Cache-Control", "Content-Encoding", "Content-Length",
    "Content-Range", "Content-Type", "ETag", "Last-Modified",
    "X-Content-Type-Options", "X-Frame-Options",
}


def create_app(origin=EPR_ORIGIN):
    app = Flask(__name__, static_folder=None)

    def forward(path):
        headers = {"Accept-Encoding": "identity"}
        for name in ("Range", "If-Range", "If-None-Match", "If-Modified-Since"):
            if name in request.headers:
                headers[name] = request.headers[name]

        try:
            upstream = requests.request(request.method, origin + path, headers=headers,
                                        stream=True, timeout=(5, 30), allow_redirects=False)
        except requests.RequestException:
            abort(502)
        if 300 <= upstream.status_code < 400 and upstream.status_code != 304:
            upstream.close()
            abort(502)

        response_headers = {name: upstream.headers[name] for name in RESPONSE_HEADERS if name in upstream.headers}
        # Gunicorn closes the response even when a browser abandons a range request.
        body = () if request.method == "HEAD" else upstream.raw.stream(256 * 1024, decode_content=False)
        response = Response(body, status=upstream.status_code, headers=response_headers)
        response.call_on_close(upstream.close)
        return response

    @app.get("/")
    def index():
        return forward("/product-releases")

    @app.get("/introduction.html")
    def epr_home():
        return redirect(origin + "/introduction.html")

    @app.get("/api/release-review")
    @app.get("/release-review-assets/review.css")
    @app.get("/release-review-assets/review.js")
    def viewer_resource():
        return forward(request.path)

    @app.get("/api/release-review/media/<feature_id>/<asset_id>")
    def feature_media(feature_id, asset_id):
        if not MEDIA_PATH.fullmatch(request.path):
            abort(404)
        return forward(request.path)

    @app.get("/<slug>")
    @app.get("/<slug>/<release_date>")
    def product_page(slug, release_date=None):
        if not re.fullmatch(r"[a-z0-9-]+", slug):
            abort(404)
        path = "/product-releases/" + slug
        if release_date is not None:
            if not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", release_date):
                abort(404)
            path += "/" + release_date
        return forward(path)

    return app


app = create_app()
