"""Entrypoint to launch the Hostel Management Demo application."""

import os
from backend.server import run_server

if __name__ == "__main__":
    host = os.environ.get("HOST", "0.0.0.0")
    port = int(os.environ.get("PORT", "8080"))
    run_server(host=host, port=port)
