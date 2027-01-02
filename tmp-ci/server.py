import http.server,time,socketserver
class H(http.server.BaseHTTPRequestHandler):
    def do_POST(s):
        n=int(s.headers['Content-Length']); got=0; t=time.time()
        while got<n:
            b=s.rfile.read(min(65536,n-got))
            if not b: break
            got+=len(b)
            if 'slow' in s.path: time.sleep(max(0, t+50*got/n-time.time()))
        if 'late' in s.path: time.sleep(45)
        r=('http://ok/%d'%got).encode(); s.send_response(200); s.send_header('Content-Length',str(len(r))); s.end_headers(); s.wfile.write(r)
    def log_message(*a): pass
class S(socketserver.ThreadingMixIn,http.server.HTTPServer): daemon_threads=True
S(('127.0.0.1',8099),H).serve_forever()
