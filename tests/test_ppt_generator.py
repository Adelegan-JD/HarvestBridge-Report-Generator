from pathlib import Path
from src.ppt_generator import PPTGenerator
from src.narrative import NarrativeEngine
import config

def test_ppt_generator_produces_bytes(sample_report_data, tmp_path):
    template_path = Path("templates/HarvestBridge_Template.pptx")
    assert template_path.exists()

    generator = PPTGenerator(
        config.SHAPE_MAP,
        config.KPI_DISPLAY_CONFIG,
        config.PLACEHOLDER,
    )

    narrative = NarrativeEngine(config.COMPANY).generate(sample_report_data)
    chart_img = sample_report_data  # no, use a real BytesIO from chart builder

    from src.chart_builder import ChartBuilder
    chart_bytes = ChartBuilder(config.CHART_COLORS).build_main_chart(sample_report_data)

    result = generator.generate(template_path, sample_report_data, narrative, chart_bytes)
    assert isinstance(result, bytes)
    assert len(result) > 1000