"""Local HTTP server for Excel Viewer. Run: python server.py"""
import http.server, socketserver, webbrowser, os, sys

PORT = 8080
os.chdir(os.path.dirname(os.path.abspath(__file__)))

class Handler(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *_): pass

class Server(socketserver.TCPServer):
    allow_reuse_address = True
    daemon_threads = True

print(f"Excel Viewer  →  http://localhost:{PORT}")
print("Ctrl+C to stop.\n")

with Server(("", PORT), Handler) as httpd:
    webbrowser.open(f"http://localhost:{PORT}")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
        sys.exit(0)
