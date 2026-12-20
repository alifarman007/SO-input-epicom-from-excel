"""Stand-in for the CIMS file list service (port 8012), promo screenshots only."""
import json
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

class H(BaseHTTPRequestHandler):
    def do_POST(self):
        n = int(self.headers.get("Content-Length") or 0)
        try:
            buyer = json.loads(self.rfile.read(n) or b"{}").get("buyer", "")
        except Exception:
            buyer = ""
        body = {"Buyer": buyer, "FileList": [{"fileNo": f"EPVN-0{1861 + i}", "buyer": buyer.upper()} for i in range(8)],
                "statusCode": 1002, "StatusMessage": "Success"}
        data = json.dumps(body).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)
    def log_message(self, *a):
        pass

ThreadingHTTPServer(("127.0.0.1", 8012), H).serve_forever()
