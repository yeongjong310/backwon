"""Tests for selectSaju module."""

import pytest
from selectSaju.fill_saju import (
    date_to_excel_serial,
    parse_saju_data,
)


class TestDateToExcelSerial:
    """Test date_to_excel_serial function."""

    def test_base_date(self):
        """Test conversion for base date (1899-12-30)."""
        # Excel base date is 1899-12-30
        result = date_to_excel_serial(1899, 12, 30)
        assert result == 0

    def test_day_after_base(self):
        """Test conversion for day after base date."""
        result = date_to_excel_serial(1899, 12, 31)
        assert result == 1

    def test_modern_date(self):
        """Test conversion for a modern date."""
        # 2000-01-01 should be 36526
        result = date_to_excel_serial(2000, 1, 1)
        assert result == 36526

    def test_leap_year(self):
        """Test conversion for leap year date."""
        result = date_to_excel_serial(2000, 2, 29)
        assert isinstance(result, int)
        assert result > 0


class TestParseSajuData:
    """Test parse_saju_data function."""

    def test_parse_with_names(self):
        """Test parsing with valid Korean names."""
        html = """
        <table>
            <tr><td><strong>김철수</strong></td></tr>
            <tr><td><strong>이영희</strong></td></tr>
        </table>
        """
        result = parse_saju_data(html)

        assert "name1" in result
        assert "name2" in result
        assert result["name1"] == "김철수"
        assert result["name2"] == "이영희"

    def test_parse_empty_html(self):
        """Test parsing with empty HTML."""
        html = ""
        result = parse_saju_data(html)

        assert isinstance(result, dict)
        assert "name1" in result
        assert "name2" in result

    def test_parse_with_missing_names(self):
        """Test parsing with missing names."""
        html = "<table></table>"
        result = parse_saju_data(html)

        assert result.get("name1") == ""
        assert result.get("name2") == ""

    def test_parse_returns_dict(self):
        """Test that parse_saju_data returns a dictionary with name keys."""
        html = "<html></html>"
        result = parse_saju_data(html)

        assert isinstance(result, dict)
        # Always returns at least name1 and name2 keys
        assert "name1" in result
        assert "name2" in result
