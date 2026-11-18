"""Per-export conversion from stored XLSX column widths to display pixels."""
import math
from contextlib import contextmanager
from contextvars import ContextVar


DEFAULT_METRICS = {"pixels_per_width": 7.0, "pixel_offset": 5.0}
_metrics = ContextVar("column_metrics", default=DEFAULT_METRICS)


def validate_metrics(value):
    if not isinstance(value, dict) or set(value) != set(DEFAULT_METRICS):
        raise ValueError("column_width_calibration 需要 pixels_per_width 和 pixel_offset")
    for key, number in value.items():
        if type(number) not in (int, float) or not math.isfinite(number):
            raise ValueError("列宽校准值必须是有限数值")
        if number < 0 or (key == "pixels_per_width" and number == 0):
            raise ValueError("pixels_per_width 必须大于0，pixel_offset 不得小于0")
    return dict(value)


@contextmanager
def calibrated_widths(value=None):
    token = _metrics.set(validate_metrics(DEFAULT_METRICS if value is None else value))
    try:
        yield
    finally:
        _metrics.reset(token)


def column_pixels(width):
    metrics = _metrics.get()
    return float(width) * metrics["pixels_per_width"] + metrics["pixel_offset"]


def width_from_pixels(pixels):
    metrics = _metrics.get()
    return (float(pixels) - metrics["pixel_offset"]) / metrics["pixels_per_width"]


def width_increment_pixels():
    return _metrics.get()["pixels_per_width"]
