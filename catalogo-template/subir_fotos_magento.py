#!/usr/bin/env python3
"""Sube a Magento la foto de productos que existen allá pero no tienen imagen.

Qué hace: por cada SKU pasado, toma imagenes_extra/<sku>.*, la aplana sobre
blanco, la pasa a JPG <=1500 px q88 y la carga como image/small_image/
thumbnail/swatch_image (receta que evita el placeholder de caché de Magento
con PNG RGBA). Si el producto ya tiene una foto, lo saltea.

Uso:   /usr/bin/python3 subir_fotos_magento.py 05702 06348 ...
Input: .env (MAGENTO_BASE_URL, MAGENTO_ACCESS_TOKEN) + imagenes_extra/
Output: una línea por SKU (✓ subida / = ya tenía / ✗ error)
"""
import base64, io, json, os, sys, urllib.request
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from generar_desde_lista import find_local_image, load_env  # noqa: E402

env = load_env(os.path.join(HERE, ".env"))
BASE = env["MAGENTO_BASE_URL"].rstrip("/")
HDR = {"Authorization": f"Bearer {env['MAGENTO_ACCESS_TOKEN']}", "Content-Type": "application/json"}


def api(method, path, body=None):
    req = urllib.request.Request(f"{BASE}/rest/all/V1{path}", method=method, headers=HDR,
                                 data=json.dumps(body).encode() if body else None)
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.loads(r.read() or "null")


def a_jpg(path):
    im = Image.open(path)
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        fondo = Image.new("RGB", im.size, "white")
        fondo.paste(im, mask=im.split()[-1])
        im = fondo
    im = im.convert("RGB")
    im.thumbnail((1500, 1500))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=88)
    return buf.getvalue()


for sku in sys.argv[1:]:
    try:
        prod = api("GET", f"/products/{sku}")
        if prod.get("media_gallery_entries"):
            print(f"= {sku}: ya tiene foto en Magento"); continue
        path = find_local_image(HERE, sku)
        if not path:
            print(f"✗ {sku}: no hay archivo en imagenes_extra/"); continue
        entry = {"entry": {
            "media_type": "image", "label": prod["name"], "position": 1, "disabled": False,
            "types": ["image", "small_image", "thumbnail", "swatch_image"],
            "content": {"base64_encoded_data": base64.b64encode(a_jpg(path)).decode(),
                        "type": "image/jpeg", "name": f"{sku}.jpg"}}}
        api("POST", f"/products/{sku}/media", entry)
        print(f"✓ {sku}: subida ({prod['name']})")
    except Exception as e:
        print(f"✗ {sku}: {e}")
