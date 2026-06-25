import io
from src.chart_builder import ChartBuilder
import config

def test_build_main_chart_returns_png(sample_report_data):
    builder = ChartBuilder(config.CHART_COLORS)
    img = builder.build_main_chart(sample_report_data)
    assert isinstance(img, io.BytesIO)
    img.seek(0)
    header = img.read(8)
    assert header.startswith(b"\x89PNG\r\n\x1a\n")
    assert img.getbuffer().nbytes > 1000