"""Impresión con el cuadro de Windows 11 y su vista previa.

El cuadro moderno de Windows solo enseña la vista previa si el programa le da las páginas. Esto se hace con
IPrintManagerInterop (el mismo cuadro, enganchado a nuestra ventana) y un «origen de documento» propio:
- Vista previa: Windows pide cada página (MakePage) y se la damos como imagen en una superficie DXGI.
- Imprimir: Windows nos da su destino (MakeDocument) y le pasamos las páginas con Direct2D (ID2D1PrintControl).
La impresora, las copias, el color, la doble cara, el papel y la orientación los elige la persona en ese cuadro.

Uso: `print_pages(ventana, título, proveedor)`; el proveedor tiene `count()` y `page(i, dpi)`, que devuelve
(QImage, (ancho_pulgadas, alto_pulgadas) o None). Devuelve True (enviado), False (cancelado) o lanza
`Unsupported` si este Windows no tiene el cuadro moderno (entonces se usa la impresión de Qt).

Las llamadas de Windows pueden llegar desde otros hilos: el dibujo con Qt se hace siempre en el hilo principal.
"""
import ctypes
import math
import threading
import time
import traceback
from ctypes import POINTER, Structure, WINFUNCTYPE, byref, c_float, c_int, c_long, c_uint32, c_ulong, c_void_p, \
    c_wchar_p

from PySide6.QtCore import QEventLoop, QObject, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QImage, QPainter, QTransform

HRESULT = c_long
S_OK = 0
E_FAIL = -2147467259          # 0x80004005
E_NOINTERFACE = -2147467262   # 0x80004002
E_POINTER = -2147467261


class Unsupported(Exception):
    """Este Windows no ofrece el cuadro de impresión moderno."""


class GUID(Structure):
    _fields_ = [("d1", c_ulong), ("d2", ctypes.c_ushort), ("d3", ctypes.c_ushort), ("d4", ctypes.c_ubyte * 8)]

    def __init__(self, s=None):
        super().__init__()
        if s:
            h = s.replace("-", "")
            self.d1, self.d2, self.d3 = int(h[:8], 16), int(h[8:12], 16), int(h[12:16], 16)
            for i in range(8):
                self.d4[i] = int(h[16 + 2 * i:18 + 2 * i], 16)

    def __eq__(self, o):
        return bytes(self) == bytes(o)

    def __hash__(self):
        return hash(bytes(self))


IID_IUnknown = GUID("00000000-0000-0000-c000-000000000046")
IID_IInspectable = GUID("af86e2e0-b12d-4c6a-9c5a-d7aa65101e90")
IID_IAgileObject = GUID("94ea2b94-e9cc-49e0-c0ff-ee64ca8f5b90")
IID_IMarshal = GUID("00000003-0000-0000-c000-000000000046")
IID_IPrintManagerInterop = GUID("c5435a42-8d43-4e7b-a68a-ef311e392087")
IID_IPrintManager = GUID("ff2a9694-8c99-44fd-ae4a-19d9aa9a0f0a")
IID_IAsyncOperation_bool = GUID("cdb5efb3-5788-509d-9be1-71ccb8a3362a")
IID_AsyncCompleted_bool = GUID("c1d3d1a2-ae17-5a5f-b5a2-bdcc8844889a")
IID_TaskRequestedHandler = GUID("8a8cb877-70c5-54ce-8b42-d790e2914859")
IID_TaskCompletedHandler = GUID("b0b02549-b9ad-5226-898a-7b563b46640c")
IID_SourceRequestedHandler = GUID("6c109fa8-5cb6-4b3a-8663-f39cb02dc9b4")
IID_IPrintTaskOptionsCore = GUID("1bdbb474-4ed1-41eb-be3c-72d18ed67337")
IID_IPrintTaskOptionsCoreProperties = GUID("c1b71832-9e93-4e55-814b-3326a59efce1")
IID_IPrintDocumentSource = GUID("dedc0c30-f1eb-47df-aae6-ed5427511f01")
IID_IPrintDocumentPageSource = GUID("a96bb1db-172e-4667-82b5-ad97a252318f")
IID_IPrintPreviewPageCollection = GUID("0b31cc62-d7ec-4747-9d6e-f2537d870f2b")
IID_IPrintPreviewDxgiPackageTarget = GUID("1a6dd0ad-1e2a-4e99-a5ba-91f17818290e")
IID_IDXGISurface = GUID("cafcb56c-6ac3-4889-bf47-9e23bbd260ec")
IID_IDXGIDevice = GUID("54ec77fa-1377-44e6-8c32-88fd5f44c84c")
IID_ID2D1Factory1 = GUID("bb12d362-daee-4b9a-aa1d-14ba401cfa1f")
IID_IWICImagingFactory = GUID("ec5ec8a9-c395-4314-9c77-54d7a935ff70")
CLSID_WICImagingFactory2 = GUID("317d06e8-5f24-433d-bdf7-79ce68d8abc2")
IID_IPrintTaskOptions2 = GUID("eb9b1606-9a36-4b59-8617-b217849262e1")
IID_IPrintTaskOptionsCoreUIConfiguration = GUID("62e69e23-9a1e-4336-b74f-3cc7f4cff709")
IID_IStandardPrintTaskOptionsStatic3 = GUID("bbf68e86-3858-41b3-a799-55dd9888d475")

JOB_PAGE_APPLICATION_DEFINED = 0xFFFFFFFF
ORIENT_PORTRAIT, ORIENT_LANDSCAPE = 3, 5
COMPLETION = {0: "abandonada", 1: "cancelada", 2: "fallida", 3: "enviada"}


class SizeF(Structure):
    _fields_ = [("w", c_float), ("h", c_float)]


class RectF(Structure):        # Windows.Foundation.Rect: X, Y, Width, Height
    _fields_ = [("x", c_float), ("y", c_float), ("w", c_float), ("h", c_float)]


class PageDescription(Structure):
    _fields_ = [("size", SizeF), ("imageable", RectF), ("dpi_x", c_uint32), ("dpi_y", c_uint32)]


class D2DRect(Structure):      # D2D1_RECT_F: left, top, right, bottom
    _fields_ = [("l", c_float), ("t", c_float), ("r", c_float), ("b", c_float)]


class D2DSizeU(Structure):
    _fields_ = [("w", c_uint32), ("h", c_uint32)]


class D2DBitmapProps(Structure):
    _fields_ = [("format", c_uint32), ("alpha", c_uint32), ("dpi_x", c_float), ("dpi_y", c_float)]


class D2DPrintProps(Structure):
    _fields_ = [("font_subset", c_int), ("raster_dpi", c_float), ("color_space", c_int)]


class Tex2DDesc(Structure):
    _fields_ = [("w", c_uint32), ("h", c_uint32), ("mips", c_uint32), ("array", c_uint32), ("format", c_uint32),
                ("samples", c_uint32), ("quality", c_uint32), ("usage", c_uint32), ("bind", c_uint32),
                ("cpu", c_uint32), ("misc", c_uint32)]


class SubresourceData(Structure):
    _fields_ = [("mem", c_void_p), ("pitch", c_uint32), ("slice", c_uint32)]


# ---------------------------------------------------------------- llamar a interfaces COM por su tabla
def _call(ptr, index, argtypes, *args, restype=HRESULT, check=True):
    vt = ctypes.cast(ptr, POINTER(POINTER(c_void_p)))[0]
    fn = WINFUNCTYPE(restype, c_void_p, *argtypes)(vt[index])
    r = fn(ptr, *args)
    if restype is HRESULT and check and r < 0:
        raise OSError(f"Error de Windows 0x{r & 0xFFFFFFFF:08X} (método {index})")
    return r


def _release(ptr):
    if ptr:
        _call(ptr, 2, [], restype=c_ulong)


def _addref(ptr):
    if ptr:
        _call(ptr, 1, [], restype=c_ulong)


def _qi(ptr, iid):
    out = c_void_p()
    _call(ptr, 0, [POINTER(GUID), POINTER(c_void_p)], byref(iid), byref(out))
    return out.value


def _hstring(text):
    hs = c_void_p()
    r = _combase.WindowsCreateString(c_wchar_p(text), len(text), byref(hs))
    if r < 0:
        raise OSError("WindowsCreateString")
    return hs


try:
    _combase = ctypes.WinDLL("combase")
    _combase.WindowsCreateString.argtypes = [c_wchar_p, c_uint32, POINTER(c_void_p)]
    _combase.WindowsCreateString.restype = HRESULT
    _combase.WindowsDeleteString.argtypes = [c_void_p]
    _combase.RoGetActivationFactory.argtypes = [c_void_p, POINTER(GUID), POINTER(c_void_p)]
    _combase.RoGetActivationFactory.restype = HRESULT
    _ole32 = ctypes.WinDLL("ole32")
    _ole32.CoCreateFreeThreadedMarshaler.argtypes = [c_void_p, POINTER(c_void_p)]
    _ole32.CoCreateFreeThreadedMarshaler.restype = HRESULT
    _ole32.CoCreateInstance.argtypes = [POINTER(GUID), c_void_p, c_uint32, POINTER(GUID), POINTER(c_void_p)]
    _ole32.CoCreateInstance.restype = HRESULT
except (OSError, AttributeError):          # no es Windows o es muy antiguo
    _combase = None


# ---------------------------------------------------------------- objetos COM propios
_QI = WINFUNCTYPE(HRESULT, c_void_p, POINTER(GUID), POINTER(c_void_p))
_REF = WINFUNCTYPE(c_ulong, c_void_p)
import os as _os
_LOG = _os.environ.get("WINPRINT_LOG")


def _log(*a):
    if _LOG:
        with open(_LOG, "a", encoding="utf-8") as fh:
            fh.write(f"{time.strftime('%H:%M:%S')} [{threading.current_thread().name}] " + " ".join(map(str, a)) + "\n")


_KEEP = []          # los objetos COM no se liberan nunca: Windows puede llamarlos después de cerrar el cuadro


class ComObject:
    """Objeto COM hecho a mano. `interfaces`: lista de (lista de IID, [(argtypes, función), ...]).
    Cada interfaz tiene su propio puntero; todas comparten identidad, cuenta de referencias y el
    serializador de libre subproceso (para que Windows pueda llamarlo desde cualquier hilo)."""

    def __init__(self, interfaces):
        self._refs = 1
        self._lock = threading.Lock()
        self._parts = []
        self._keep = []
        for iids, methods in interfaces:
            funcs = [_QI(self._query), _REF(self._addref), _REF(self._release)]
            for argtypes, fn in methods:
                funcs.append(WINFUNCTYPE(HRESULT, c_void_p, *argtypes)(self._guard(fn)))
            vt = (c_void_p * len(funcs))(*[ctypes.cast(f, c_void_p).value for f in funcs])
            obj = (c_void_p * 1)(ctypes.addressof(vt))
            self._keep += [funcs, vt, obj]
            self._parts.append((iids, ctypes.addressof(obj)))
        self._ftm = c_void_p()
        if _ole32.CoCreateFreeThreadedMarshaler(c_void_p(self.ptr), byref(self._ftm)) < 0:
            self._ftm = c_void_p()
        _KEEP.append(self)

    @property
    def ptr(self):
        return self._parts[0][1]

    def part(self, iid):
        for iids, p in self._parts:
            if iid in iids:
                return p
        return None

    @staticmethod
    def _guard(fn):
        def wrapper(this, *args):
            _log("->", fn.__name__, args)
            try:
                r = fn(*args)
                _log("<-", fn.__name__, r)
                return S_OK if r is None else r
            except Exception:
                _log("ERROR", fn.__name__, traceback.format_exc())
                traceback.print_exc()
                return E_FAIL
        return wrapper

    def _query(self, this, riid, ppv):
        if not ppv:
            return E_POINTER
        iid = riid[0]
        if iid == IID_IMarshal and self._ftm.value:
            return _call(self._ftm.value, 0, [POINTER(GUID), POINTER(c_void_p)], riid, ppv, check=False)
        if iid in (IID_IUnknown, IID_IAgileObject):
            p = self.ptr
        elif iid == IID_IInspectable:
            p = next((pp for iids, pp in self._parts if IID_IInspectable in iids), None)
        else:
            p = self.part(iid)
        if p is None:
            ppv[0] = None
            return E_NOINTERFACE
        ppv[0] = p
        self._addref(this)
        return S_OK

    def _addref(self, this):
        with self._lock:
            self._refs += 1
            return self._refs

    def _release(self, this):
        with self._lock:
            self._refs -= 1
            return max(self._refs, 0)


def _inspectable_methods():
    """GetIids, GetRuntimeClassName y GetTrustLevel (para las interfaces WinRT que implementamos)."""
    def get_iids(count, iids):
        count[0] = 0
        iids[0] = None

    def get_name(name):
        name[0] = None

    def get_trust(level):
        level[0] = 0
    return [([POINTER(c_ulong), POINTER(c_void_p)], get_iids), ([POINTER(c_void_p)], get_name),
            ([POINTER(c_int)], get_trust)]


def _delegate(iid, argtypes, fn):
    return ComObject([([iid], [(argtypes, fn)])])


# ---------------------------------------------------------------- hilo principal
class _MainThread(QObject):
    run = Signal(object)

    def __init__(self):
        super().__init__()
        self.run.connect(self._run, Qt.QueuedConnection)

    @staticmethod
    def _run(job):
        job()


_main = None


def _on_main(fn, *args):
    """Ejecuta fn en el hilo de Qt y espera el resultado."""
    if threading.current_thread() is threading.main_thread():
        return fn(*args)
    done = threading.Event()
    box = {}

    def job():
        try:
            box["r"] = fn(*args)
        except Exception as e:
            box["e"] = e
        done.set()
    _main.run.emit(job)
    done.wait()
    if "e" in box:
        raise box["e"]
    return box["r"]


# ---------------------------------------------------------------- composición de la hoja
def compose(provider, index, desc, dpi):
    """La hoja entera (con el papel elegido) a `dpi`, con la página centrada en la zona imprimible."""
    k = dpi / 96.0
    w, h = max(1, math.ceil(desc.size.w * k)), max(1, math.ceil(desc.size.h * k))
    paper = QImage(w, h, QImage.Format_ARGB32_Premultiplied)
    paper.fill(Qt.white)
    ir = desc.imageable
    area = QRectF(ir.x * k, ir.y * k, ir.w * k, ir.h * k) if ir.w > 0 and ir.h > 0 else QRectF(0, 0, w, h)
    img, natural = provider.page(index, dpi)
    if img is None or img.isNull():
        return paper
    nat_w, nat_h = natural if natural else (None, None)
    # gira la página si no encaja con la orientación del papel
    if (img.width() > img.height()) != (area.width() > area.height()) and img.width() != img.height():
        img = img.transformed(QTransform().rotate(90))
        if natural:
            nat_w, nat_h = nat_h, nat_w
    s = min(area.width() / img.width(), area.height() / img.height())
    if natural:                                        # nunca más grande que su tamaño real
        s = min(s, nat_w * dpi / img.width(), nat_h * dpi / img.height())
    dw, dh = img.width() * s, img.height() * s
    p = QPainter(paper)
    p.setRenderHint(QPainter.SmoothPixmapTransform)
    p.drawImage(QRectF(area.x() + (area.width() - dw) / 2, area.y() + (area.height() - dh) / 2, dw, dh), img)
    p.end()
    return paper


# ---------------------------------------------------------------- Direct3D / Direct2D
_d3d = None


def _d3d_device():
    global _d3d
    if _d3d is None:
        d3d11 = ctypes.WinDLL("d3d11")
        dev, lvl, ctx = c_void_p(), c_uint32(), c_void_p()
        for driver in (1, 5):                       # hardware y, si falla, WARP (por software)
            r = d3d11.D3D11CreateDevice(None, driver, None, 0x20, None, 0, 7, byref(dev), byref(lvl), byref(ctx))
            if r >= 0:
                break
        else:
            raise OSError("No se pudo crear el dispositivo Direct3D.")
        _release(ctx.value)
        _d3d = dev.value
    return _d3d


def _surface_from_image(img):
    """Textura BGRA con la imagen (para la vista previa); devuelve su IDXGISurface."""
    img = img.convertToFormat(QImage.Format_ARGB32_Premultiplied)
    raw = bytes(img.constBits())
    buf = (ctypes.c_char * len(raw)).from_buffer_copy(raw)
    data = SubresourceData(ctypes.addressof(buf), img.bytesPerLine(), 0)
    desc = Tex2DDesc(img.width(), img.height(), 1, 1, 87, 1, 0, 0, 0x8 | 0x20, 0, 0)
    tex = c_void_p()
    _call(_d3d_device(), 5, [POINTER(Tex2DDesc), POINTER(SubresourceData), POINTER(c_void_p)],
          byref(desc), byref(data), byref(tex))
    try:
        return _qi(tex.value, IID_IDXGISurface)
    finally:
        _release(tex.value)


class _D2DPrinter:
    """Manda páginas (imágenes) al destino de Windows con ID2D1PrintControl."""

    def __init__(self, target):
        self.objs = []
        d2d1 = ctypes.WinDLL("d2d1")
        d2d1.D2D1CreateFactory.argtypes = [c_int, POINTER(GUID), c_void_p, POINTER(c_void_p)]
        d2d1.D2D1CreateFactory.restype = HRESULT
        f = c_void_p()
        if d2d1.D2D1CreateFactory(1, byref(IID_ID2D1Factory1), None, byref(f)) < 0:
            raise OSError("No se pudo crear Direct2D.")
        self.factory = f.value
        self.dxgi = _qi(_d3d_device(), IID_IDXGIDevice)
        dev = c_void_p()
        _call(self.factory, 17, [c_void_p, POINTER(c_void_p)], self.dxgi, byref(dev))
        self.device = dev.value
        wic = c_void_p()
        r = _ole32.CoCreateInstance(byref(CLSID_WICImagingFactory2), None, 1, byref(IID_IWICImagingFactory),
                                    byref(wic))
        if r < 0:
            raise OSError("No se pudo crear WIC.")
        self.wic = wic.value
        ctrl = c_void_p()
        props = D2DPrintProps(0, 300.0, 1)
        _call(self.device, 5, [c_void_p, c_void_p, POINTER(D2DPrintProps), POINTER(c_void_p)],
              self.wic, target, byref(props), byref(ctrl))
        self.control = ctrl.value
        dc = c_void_p()
        _call(self.device, 4, [c_int, POINTER(c_void_p)], 0, byref(dc))
        self.dc = dc.value

    def add_page(self, img, dpi, page_w, page_h):
        img = img.convertToFormat(QImage.Format_ARGB32_Premultiplied)
        raw = bytes(img.constBits())
        buf = (ctypes.c_char * len(raw)).from_buffer_copy(raw)
        cl = c_void_p()
        _call(self.dc, 67, [POINTER(c_void_p)], byref(cl))
        bmp = c_void_p()
        try:
            _call(self.dc, 74, [c_void_p], cl.value, restype=None)                  # SetTarget
            _call(self.dc, 48, [], restype=None)                                     # BeginDraw
            props = D2DBitmapProps(87, 1, float(dpi), float(dpi))
            _call(self.dc, 4, [D2DSizeU, c_void_p, c_uint32, POINTER(D2DBitmapProps), POINTER(c_void_p)],
                  D2DSizeU(img.width(), img.height()), ctypes.addressof(buf), img.bytesPerLine(), byref(props),
                  byref(bmp))
            dest = D2DRect(0, 0, page_w, page_h)
            _call(self.dc, 26, [c_void_p, POINTER(D2DRect), c_float, c_int, c_void_p], bmp.value, byref(dest),
                  1.0, 1, None, restype=None)                                        # DrawBitmap
            _call(self.dc, 49, [c_void_p, c_void_p], None, None)                     # EndDraw
            _call(self.dc, 74, [c_void_p], None, restype=None)
            _call(cl.value, 5, [])                                                   # Close
            _call(self.control, 3, [c_void_p, SizeF, c_void_p, c_void_p, c_void_p],
                  cl.value, SizeF(page_w, page_h), None, None, None)                 # AddPage
        finally:
            _release(bmp.value)
            _release(cl.value)

    def close(self):
        try:
            _call(self.control, 4, [])
        finally:
            for p in (self.dc, self.control, self.wic, self.device, self.dxgi, self.factory):
                _release(p)


# ---------------------------------------------------------------- páginas elegidas
def _selected_pages(options, n):
    """Índices (desde 0) de las páginas que la persona ha elegido en el cuadro; todas si no eligió nada."""
    allp = list(range(n))
    try:
        o2 = _qi(options, IID_IPrintTaskOptions2)
    except OSError:
        return allp
    vec = c_void_p()
    try:
        _call(o2, 7, [POINTER(c_void_p)], byref(vec))
        size = c_uint32()
        _call(vec.value, 7, [POINTER(c_uint32)], byref(size))
        out = []
        for k in range(size.value):
            rng = c_void_p()
            _call(vec.value, 6, [c_uint32, POINTER(c_void_p)], k, byref(rng))
            a, b = c_int(), c_int()
            _call(rng.value, 6, [POINTER(c_int)], byref(a))
            _call(rng.value, 7, [POINTER(c_int)], byref(b))
            _release(rng.value)
            lo, hi = sorted((a.value, b.value if b.value > 0 else a.value))
            out += [i - 1 for i in range(max(lo, 1), min(hi, n) + 1) if i - 1 not in out]
        return out or allp
    except OSError:
        return allp
    finally:
        _release(vec.value)
        _release(o2)


def _enable_page_ranges(opts):
    """Muestra «Páginas» (todas o un intervalo) en el cuadro de Windows."""
    o2 = _qi(opts, IID_IPrintTaskOptions2)
    try:
        ro = c_void_p()
        _call(o2, 6, [POINTER(c_void_p)], byref(ro))
        _call(ro.value, 6, [ctypes.c_bool], True, check=False)       # AllowAllPages
        _call(ro.value, 10, [ctypes.c_bool], True, check=False)      # AllowCustomSetOfPages
        _release(ro.value)
    finally:
        _release(o2)
    hs = _hstring("Windows.Graphics.Printing.StandardPrintTaskOptions")
    statics = c_void_p()
    try:
        r = _combase.RoGetActivationFactory(hs, byref(IID_IStandardPrintTaskOptionsStatic3), byref(statics))
    finally:
        _combase.WindowsDeleteString(hs)
    if r < 0:
        return
    name = c_void_p()
    try:
        _call(statics.value, 6, [POINTER(c_void_p)], byref(name))
        ui = _qi(opts, IID_IPrintTaskOptionsCoreUIConfiguration)
        vec = c_void_p()
        try:
            _call(ui, 6, [POINTER(c_void_p)], byref(vec))
            idx, found = c_uint32(), ctypes.c_bool()
            _call(vec.value, 9, [c_void_p, POINTER(c_uint32), POINTER(ctypes.c_bool)], name, byref(idx), byref(found))
            if not found.value:
                _call(vec.value, 13, [c_void_p], name)                  # Append
        finally:
            _release(vec.value)
            _release(ui)
    finally:
        if name.value:
            _combase.WindowsDeleteString(name)
        _release(statics.value)


# ---------------------------------------------------------------- el origen del documento
class _Source:
    def __init__(self, provider, status):
        self.provider = provider
        self.status = status
        self.preview = None
        self.desc = None
        self.pages = []
        self.obj = ComObject([
            ([IID_IPrintDocumentSource, IID_IInspectable], _inspectable_methods()),
            ([IID_IPrintDocumentPageSource], [
                ([c_void_p, POINTER(c_void_p)], self.get_preview_collection),
                ([c_void_p, c_void_p], self.make_document)]),
            ([IID_IPrintPreviewPageCollection], [
                ([c_uint32, c_void_p], self.paginate),
                ([c_uint32, c_float, c_float], self.make_page)]),
        ])

    @staticmethod
    def _desc(options, page=1):
        core = _qi(options, IID_IPrintTaskOptionsCore)
        try:
            d = PageDescription()
            _call(core, 6, [c_uint32, POINTER(PageDescription)], page, byref(d))
            return d
        finally:
            _release(core)

    def get_preview_collection(self, target, out):
        pv = c_void_p()
        _call(target, 4, [POINTER(GUID), POINTER(GUID), POINTER(c_void_p)],
              byref(IID_IPrintPreviewDxgiPackageTarget), byref(IID_IPrintPreviewDxgiPackageTarget), byref(pv))
        if self.preview:
            _release(self.preview)
        self.preview = pv.value
        p = self.obj.part(IID_IPrintPreviewPageCollection)
        self.obj._addref(None)
        out[0] = p

    def paginate(self, current, options):
        self.desc = self._desc(options)
        self.pages = _selected_pages(options, _on_main(self.provider.count))
        _call(self.preview, 3, [c_int, c_uint32], 0, len(self.pages))   # SetJobPageCount(FinalPageCount)
        _call(self.preview, 5, [])                                      # InvalidatePreview

    def make_page(self, page, width, height):
        if not self.preview or not self.desc:
            return E_FAIL
        if page == JOB_PAGE_APPLICATION_DEFINED:
            page = 1
        if not 1 <= page <= len(self.pages):
            return S_OK
        d = self.desc
        dpi = 96.0
        if width > 0 and height > 0 and d.size.w > 0 and d.size.h > 0:
            dpi = 96.0 * min(width / d.size.w, height / d.size.h)
        dpi = max(48.0, min(dpi, 200.0))
        img = _on_main(compose, self.provider, self.pages[page - 1], d, dpi)
        surf = _surface_from_image(img)
        try:
            _call(self.preview, 4, [c_uint32, c_void_p, c_float, c_float], page, surf, dpi, dpi)
        finally:
            _release(surf)

    def make_document(self, options, target):
        self.status["printing"] = True
        out = None
        try:
            out = _D2DPrinter(target)
            pages = _selected_pages(options, _on_main(self.provider.count))
            for k, i in enumerate(pages):
                d = self._desc(options, k + 1)
                img = _on_main(compose, self.provider, i, d, 300.0)
                out.add_page(img, 300.0, d.size.w, d.size.h)
            out.close()
            out = None
        except Exception:
            traceback.print_exc()
            try:
                _call(target, 5, [])                     # Cancel
            except OSError:
                pass
            self.status["error"] = True
            raise
        finally:
            self.status["printing"] = False


# ---------------------------------------------------------------- mostrar el cuadro
_busy = False


def available():
    return _combase is not None


def print_pages(window, title, provider, landscape=None, page_ranges=True):
    """Abre el cuadro de impresión de Windows con la vista previa. True si se envió a la impresora."""
    global _main, _busy
    if _combase is None:
        raise Unsupported("Sin WinRT")
    if _busy:
        return False
    if _main is None:
        _main = _MainThread()
    hwnd = int(window.winId())
    hs = _hstring("Windows.Graphics.Printing.PrintManager")
    interop = c_void_p()
    try:
        r = _combase.RoGetActivationFactory(hs, byref(IID_IPrintManagerInterop), byref(interop))
    finally:
        _combase.WindowsDeleteString(hs)
    if r < 0 or not interop.value:
        raise Unsupported(f"PrintManager 0x{r & 0xFFFFFFFF:08X}")
    status = {"done": False, "ui_done": False, "result": None, "task": None, "printing": False, "error": False}
    source = _Source(provider, status)
    title_hs = _hstring(title or "Documento")
    pm = c_void_p()
    token = ctypes.c_int64()
    completed_token = ctypes.c_int64()

    def on_source_requested(args):
        _call(args, 7, [c_void_p], source.obj.part(IID_IPrintDocumentSource))      # SetSource

    source_handler = _delegate(IID_SourceRequestedHandler, [c_void_p], on_source_requested)

    def on_completed(sender, args):
        v = c_int()
        _call(args, 6, [POINTER(c_int)], byref(v))
        status["result"] = v.value
        status["done"] = True
        _log("completed", COMPLETION.get(v.value, v.value))

    completed_handler = _delegate(IID_TaskCompletedHandler, [c_void_p, c_void_p], on_completed)

    def on_task_requested(sender, args):
        req = c_void_p()
        _call(args, 6, [POINTER(c_void_p)], byref(req))
        try:
            task = c_void_p()
            _call(req.value, 7, [c_void_p, c_void_p, POINTER(c_void_p)], title_hs,
                  source_handler.part(IID_SourceRequestedHandler), byref(task))
            status["task"] = task.value
            opts = c_void_p()
            _call(task.value, 8, [POINTER(c_void_p)], byref(opts))
            try:
                if landscape is not None:
                    props = _qi(opts.value, IID_IPrintTaskOptionsCoreProperties)
                    _call(props, 10, [c_int], ORIENT_LANDSCAPE if landscape else ORIENT_PORTRAIT, check=False)
                    _release(props)
                if page_ranges:
                    try:
                        _enable_page_ranges(opts.value)
                    except OSError:
                        traceback.print_exc()
            finally:
                _release(opts.value)
            _call(task.value, 15, [c_void_p, POINTER(ctypes.c_int64)],
                  completed_handler.part(IID_TaskCompletedHandler), byref(completed_token))
        finally:
            _release(req.value)

    requested_handler = _delegate(IID_TaskRequestedHandler, [c_void_p, c_void_p], on_task_requested)

    def on_ui_done(op, async_status):
        ok = ctypes.c_bool()
        if async_status == 1:                       # Completed
            _call(op, 8, [POINTER(ctypes.c_bool)], byref(ok), check=False)
        status["ui_ok"] = bool(ok.value)
        status["ui_done"] = True
        _log("ui", async_status, ok.value)

    ui_handler = _delegate(IID_AsyncCompleted_bool, [c_void_p, c_int], on_ui_done)
    op = c_void_p()
    _busy = True
    try:
        _call(interop.value, 6, [c_void_p, POINTER(GUID), POINTER(c_void_p)], hwnd, byref(IID_IPrintManager),
              byref(pm))
        _call(pm.value, 6, [c_void_p, POINTER(ctypes.c_int64)], requested_handler.part(IID_TaskRequestedHandler),
              byref(token))
        try:
            _call(interop.value, 7, [c_void_p, POINTER(GUID), POINTER(c_void_p)], hwnd,
                  byref(IID_IAsyncOperation_bool), byref(op))
            _call(op.value, 6, [c_void_p], ui_handler.part(IID_AsyncCompleted_bool))
            loop = QEventLoop()
            timer = QTimer()
            timer.setInterval(50)
            ui_closed_at = [None]

            started = time.monotonic()

            def tick():
                # ShowPrintUIForWindowAsync termina al abrirse el cuadro: lo que manda es PrintTask.Completed
                if status["done"]:
                    loop.quit()
                elif status["ui_done"] and status["task"] is None and time.monotonic() - started > 5:
                    loop.quit()                         # no llegó a crearse la tarea
            timer.timeout.connect(tick)
            timer.start()
            loop.exec()
            timer.stop()
        finally:
            _call(pm.value, 7, [ctypes.c_int64], token, check=False)
            if status["task"]:
                _call(status["task"], 16, [ctypes.c_int64], completed_token, check=False)
                _release(status["task"])
            _release(op.value)
            _release(pm.value)
    finally:
        _busy = False
        _release(interop.value)
        _combase.WindowsDeleteString(title_hs)
    if status["error"]:
        raise OSError("No se pudo mandar el documento a la impresora.")
    return status["result"] == 3
