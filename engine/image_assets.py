"""Local diagram assets for deterministic XLSX embedding; no network fetching."""
import hashlib
import math
import re
from pathlib import Path
from urllib.parse import unquote


def image_path(block, source_dir=None):
    raw = str(block.get('path', ''))
    if not raw or re.match(r'^[a-zA-Z][a-zA-Z0-9+.-]*:', raw):
        raise ValueError('图片必须使用本地 PNG/JPEG 路径；远程链接不会自动下载')
    path = Path(unquote(raw)).expanduser()
    if not path.is_absolute():
        if not source_dir:
            raise ValueError('相对图片路径需要源稿目录；请使用 load_spec 或指定 _source_dir')
        path = Path(source_dir) / path
    path = path.resolve()
    if not path.is_file():
        raise ValueError(f'图片不存在：{path}')
    if path.suffix.lower() not in ('.png', '.jpg', '.jpeg'):
        raise ValueError('Excel嵌图需PNG/JPEG；SVG应保留图源并先导出对应PNG')
    return path


def inspect_image(block, source_dir=None, max_width=1100):
    from PIL import Image
    path = image_path(block, source_dir)
    try:
        with Image.open(path) as im:
            w, h = im.size
            im.verify()
    except (OSError, SyntaxError) as exc:
        raise ValueError(f'图片无法解码：{path}') from exc
    width = block.get('width_px', min(w, max_width))
    if type(width) not in (int, float) or not math.isfinite(width) or not 0 < width <= max_width:
        raise ValueError(f'图片 width_px 需在0至{max_width}之间，保持可读且不超过正文画布')
    if width > w:
        raise ValueError('图片分辨率不足，请重新导出高分辨率图，不放大位图')
    return {'asset': str(path), 'sha256': hashlib.sha256(path.read_bytes()).hexdigest(),
            'width_px': width, 'height_px': h * width / w, 'alt': block.get('alt', '')}
