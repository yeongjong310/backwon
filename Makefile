.PHONY: install test lint type-check build run clean

# Setup: Create venv and install dependencies
install:
	python3 -m venv .venv
	. .venv/bin/activate && pip install -e ".[dev]"

# Run tests
test:
	. .venv/bin/activate && pytest

# Lint code
lint:
	. .venv/bin/activate && ruff check src tests

# Type check
type-check:
	. .venv/bin/activate && mypy src

# Build executable app
build:
	. .venv/bin/activate && pyinstaller src/saju_app.spec

# Run the application
run:
	. .venv/bin/activate && selectSaju

# Clean build artifacts
clean:
	rm -rf build dist *.spec .eggs
	find . -type d -name __pycache__ -exec rm -rf {} +
	find . -type f -name "*.pyc" -delete
