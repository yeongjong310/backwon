"""Tests for selectSaju module."""

import pytest
from selectSaju.fill_saju import (
    date_to_datetime,
    parse_saju_data,
)


class TestDateToDatetime:
    """Test date_to_datetime function."""

    def test_returns_datetime(self):
        """Test that it returns a datetime object."""
        from datetime import datetime
        result = date_to_datetime(2000, 1, 1)
        assert isinstance(result, datetime)
        assert result.year == 2000
        assert result.month == 1
        assert result.day == 1

    def test_leap_year(self):
        """Test conversion for leap year date."""
        from datetime import datetime
        result = date_to_datetime(2000, 2, 29)
        assert isinstance(result, datetime)
        assert result.day == 29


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
