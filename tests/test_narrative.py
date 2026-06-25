"""
tests/test_narrative.py — Tests for the narrative engine.
"""

import pytest
from src.narrative import NarrativeEngine
import config


@pytest.fixture
def engine():
    return NarrativeEngine(config.COMPANY)


class TestCompanyHeader:
    def test_contains_company_name(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "HarvestBridge" in content.company_header

    def test_contains_stake_percentage(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "10.6%" in content.company_header


class TestQuarterlyUpdate:
    def test_contains_quarter_name(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "Q1 2026" in content.quarterly_update

    def test_contains_revenue_figure(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "3.8M" in content.quarterly_update or "USD" in content.quarterly_update

    def test_contains_yoy_comparison(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        # Revenue YoY = 36.4% — should appear
        assert "36" in content.quarterly_update

    def test_contains_loan_disbursement(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "44,200" in content.quarterly_update

    def test_contains_profitability_info(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "Gross profit" in content.quarterly_update or "gross margin" in content.quarterly_update.lower()

    def test_contains_gross_margin(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "57.3%" in content.quarterly_update

    def test_contains_workforce_info(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "201" in content.quarterly_update or "FTE" in content.quarterly_update

    def test_contains_cash_runway(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "22" in content.quarterly_update

    def test_no_hardcoded_numbers(self, engine, sample_report_data):
        """Modify a value and confirm the narrative reflects the change."""
        sample_report_data.current.total_revenue = 5000.0
        content = engine.generate(sample_report_data)
        assert "5.0M" in content.quarterly_update or "5.0" in content.quarterly_update


class TestValuationUpdate:
    def test_contains_valuation(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "33.0" in content.valuation_update or "USD" in content.valuation_update

    def test_contains_alitheia_name(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "Alitheia" in content.valuation_update

    def test_contains_series_b(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "Series B" in content.valuation_update


class TestOutlook:
    def test_contains_forward_looking_text(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert any(word in content.outlook for word in
                   ["ahead", "target", "focused", "Looking", "FY2027"])

    def test_outlook_not_empty(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert len(content.outlook) > 100

    def test_profitable_quarter_reflected(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        # Net income = 417 (positive) → should say "net income" not "net loss"
        assert "net income" in content.outlook.lower() or "profit" in content.outlook.lower()

    def test_loss_quarter_reflected(self, engine, sample_report_data):
        sample_report_data.current.net_income = -150.0
        content = engine.generate(sample_report_data)
        assert "net loss" in content.outlook.lower() or "loss" in content.outlook.lower()


class TestFooter:
    def test_contains_quarter(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "Q1 2026" in content.footer

    def test_contains_confidential(self, engine, sample_report_data):
        content = engine.generate(sample_report_data)
        assert "confidential" in content.footer.lower()