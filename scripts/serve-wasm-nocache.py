#!/usr/bin/env python3
"""Serve a directory with no caching at all.

`python3 -m http.server` answers conditional requests with a 304, so a
browser tab opened earlier keeps running the wasm it first fetched -- even
though the file on disk was rebuilt. For a dev server that is exactly wrong:
every response here says "revalidate, never reuse".
"""
import http.server
import sys


class Handler(http.server.SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        super().end_headers()


if __name__ == "__main__":
    port = int(sys.argv[2]) if len(sys.argv) > 2 else 8099
    directory = sys.argv[1] if len(sys.argv) > 1 else "."
    http.server.ThreadingHTTPServer(("127.0.0.1", port), lambda *a, **k: Handler(*a, directory=directory, **k)).serve_forever()
