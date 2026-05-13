"""
Entry point del .exe: arranca Flask en un thread y abre una ventana nativa
con PySide6 + QtWebEngine apuntando al servidor local. Sin consola, sin
navegador.
"""

import os
import socket
import sys
import threading
import time

from PySide6.QtCore import QEvent, QObject, QUrl, Slot
from PySide6.QtWebChannel import QWebChannel
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import QApplication, QFileDialog, QMainWindow

from app import app as flask_app


def _js_escape(s):
    return s.replace("\\", "\\\\").replace("'", "\\'")


class DroppableWebView(QWebEngineView):
    """QWebEngineView que acepta drops de archivos .pdf e inyecta la ruta
    en el campo pdf_path de la página."""

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)

    @staticmethod
    def _pdf_from_event(event):
        md = event.mimeData()
        if not md.hasUrls():
            return None
        for url in md.urls():
            if url.isLocalFile():
                p = url.toLocalFile()
                if p.lower().endswith(".pdf"):
                    return p
        return None

    def dragEnterEvent(self, event):
        if self._pdf_from_event(event):
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if self._pdf_from_event(event):
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        path = self._pdf_from_event(event)
        if path:
            js = (
                "(function() {"
                "  var el = document.getElementById('pdf_path');"
                "  if (!el) return;"
                f"  el.value = '{_js_escape(path)}';"
                "  el.dispatchEvent(new Event('input', {bubbles: true}));"
                "  el.dispatchEvent(new Event('change', {bubbles: true}));"
                "  el.focus();"
                "})();"
            )
            self.page().runJavaScript(js)
            event.acceptProposedAction()
            return
        super().dropEvent(event)


class DropFilter(QObject):
    """Event filter para capturar drops sobre los widgets internos que crea
    QWebEngineView (RenderWidgetHostViewQtDelegateWidget), porque a veces
    los drops no llegan al subclass directamente."""

    def __init__(self, view):
        super().__init__(view)
        self._view = view

    def eventFilter(self, obj, event):
        et = event.type()
        if et in (QEvent.Type.DragEnter, QEvent.Type.DragMove):
            if self._view._pdf_from_event(event):
                event.acceptProposedAction()
                return True
        elif et == QEvent.Type.Drop:
            path = self._view._pdf_from_event(event)
            if path:
                self._view.dropEvent(event)
                return True
        return False


class Bridge(QObject):
    """Puente JS<->Python para abrir dialogos nativos de archivo/carpeta."""

    def __init__(self, parent_widget):
        super().__init__()
        self._parent = parent_widget

    @Slot(str, str, str, result=str)
    def pickFile(self, title, name_filter, start_dir):
        path, _ = QFileDialog.getOpenFileName(
            self._parent, title or "Seleccionar archivo", start_dir or "", name_filter or ""
        )
        return path or ""

    @Slot(str, str, result=str)
    def pickFolder(self, title, start_dir):
        path = QFileDialog.getExistingDirectory(
            self._parent, title or "Seleccionar carpeta", start_dir or ""
        )
        return path or ""


def find_free_port():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def run_flask(port):
    flask_app.run(
        host="127.0.0.1",
        port=port,
        debug=False,
        use_reloader=False,
        threaded=True,
    )


def wait_for_server(port, timeout=10.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.2):
                return True
        except OSError:
            time.sleep(0.1)
    return False


def main():
    port = find_free_port()
    threading.Thread(target=run_flask, args=(port,), daemon=True).start()
    wait_for_server(port)

    qt_app = QApplication(sys.argv)
    qt_app.setApplicationName("Voucher Splitter Coliseo")

    win = QMainWindow()
    win.setWindowTitle("Voucher Splitter Coliseo")
    win.resize(1000, 820)
    win.setAcceptDrops(True)

    view = DroppableWebView()
    bridge = Bridge(win)
    channel = QWebChannel(view.page())
    channel.registerObject("bridge", bridge)
    view.page().setWebChannel(channel)
    view.load(QUrl(f"http://127.0.0.1:{port}"))
    win.setCentralWidget(view)

    drop_filter = DropFilter(view)
    qt_app.installEventFilter(drop_filter)

    win.show()

    sys.exit(qt_app.exec())


if __name__ == "__main__":
    main()
