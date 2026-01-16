#!/usr/bin/env python3
"""
Simple HTTP server for Citation Review Word Add-in
Serves files from dist/ folder on localhost:8080
"""
import http.server
import socketserver
import os
from pathlib import Path

# Change to dist directory
dist_path = Path(__file__).parent / "dist"
os.chdir(dist_path)

PORT = 8080
Handler = http.server.SimpleHTTPRequestHandler

print(f"📚 Citation Review Add-in Server")
print(f"Serving from: {dist_path}")
print(f"URL: http://localhost:{PORT}")
print(f"Taskpane: http://localhost:{PORT}/taskpane.html")
print(f"Commands: http://localhost:{PORT}/commands.html")
print(f"\nPress Ctrl+C to stop")

with socketserver.TCPServer(("", PORT), Handler) as httpd:
    print(f"✅ Server running on port {PORT}...")
    httpd.serve_forever()
