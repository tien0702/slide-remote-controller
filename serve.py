#!/usr/bin/env python3
"""Chạy Trình Chiếu Từ Xa trên laptop để điện thoại cùng mạng Wi-Fi quét QR được.

Mở trang bằng IP mạng LAN (không phải localhost), vì mã QR được tạo từ địa chỉ trang đang mở.
Truy cập bằng localhost / 127.0.0.1 sẽ được tự chuyển sang IP LAN.

Dùng:  python3 serve.py [cổng]     (mặc định 8000)
"""
import functools
import http.server
import os
import socket
import sys
import threading
import webbrowser

ROOT = os.path.dirname(os.path.abspath(__file__))


def lan_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("10.255.255.255", 1))  # không gửi gói nào, chỉ để hệ điều hành chọn card mạng
        return s.getsockname()[0]
    except OSError:
        return None
    finally:
        s.close()


class Handler(http.server.SimpleHTTPRequestHandler):
    lan = None

    def do_GET(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        if self.lan and host in ("localhost", "127.0.0.1", "0.0.0.0", "::1", "[::1]"):
            self.send_response(302)
            self.send_header("Location", f"http://{self.lan}:{self.server.server_port}{self.path}")
            self.end_headers()
            return
        super().do_GET()

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def log_message(self, fmt, *args):
        pass


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    ip = lan_ip()
    Handler.lan = ip
    handler = functools.partial(Handler, directory=ROOT)
    for p in range(port, port + 20):
        try:
            srv = http.server.ThreadingHTTPServer(("0.0.0.0", p), handler)
            break
        except OSError:
            continue
    else:
        sys.exit(f"Không mở được cổng {port}–{port + 19}.")
    port = srv.server_port

    if not ip:
        print("Không tìm thấy mạng LAN. Hãy kết nối Wi-Fi rồi chạy lại.")
        url = f"http://localhost:{port}/"
    else:
        url = f"http://{ip}:{port}/"
    print("Trình Chiếu Từ Xa đang chạy:", url)
    print("Laptop và điện thoại phải dùng CÙNG một mạng Wi-Fi.")
    print("Nếu macOS hỏi cho phép Python nhận kết nối mạng, chọn Allow.")
    print("Đóng cửa sổ này (hoặc Ctrl+C) để dừng.")
    threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
