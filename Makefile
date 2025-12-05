.PHONY: help install clean run test venv

# Variables
VENV_DIR = venv
PYTHON = $(VENV_DIR)/bin/python
PIP = $(VENV_DIR)/bin/pip
SCRIPT = main.py

help:
	@echo "Excel Invisible Character Detector - Makefile Commands"
	@echo "========================================================"
	@echo ""
	@echo "Available commands:"
	@echo "  make install    - Create virtual environment and install dependencies"
	@echo "  make run        - Run the script (prompts for file path)"
	@echo "  make run FILE=<path> - Run the script with specified file"
	@echo "  make clean      - Remove virtual environment and cache files"
	@echo "  make venv       - Create virtual environment only"
	@echo "  make test       - Run a test with sample file (if exists)"
	@echo ""
	@echo "Examples:"
	@echo "  make install"
	@echo "  make run FILE=sample.xlsx"
	@echo ""

venv:
	@echo "Creating virtual environment..."
	python3 -m venv $(VENV_DIR)
	@echo "✓ Virtual environment created in $(VENV_DIR)/"

install: venv
	@echo "Installing dependencies..."
	$(PIP) install --upgrade pip
	$(PIP) install -r requirements.txt
	@echo ""
	@echo "✓ Installation complete!"
	@echo ""
	@echo "To activate the virtual environment manually, run:"
	@echo "  source $(VENV_DIR)/bin/activate"
	@echo ""
	@echo "To run the script, use:"
	@echo "  make run"
	@echo "  or: make run FILE=your_file.xlsx"

run:
	@if [ ! -d "$(VENV_DIR)" ]; then \
		echo "❌ Virtual environment not found. Run 'make install' first."; \
		exit 1; \
	fi
	@if [ -z "$(FILE)" ]; then \
		$(PYTHON) $(SCRIPT); \
	else \
		$(PYTHON) $(SCRIPT) $(FILE); \
	fi

test:
	@if [ ! -d "$(VENV_DIR)" ]; then \
		echo "❌ Virtual environment not found. Run 'make install' first."; \
		exit 1; \
	fi
	@if [ -f "test_sample.xlsx" ]; then \
		$(PYTHON) $(SCRIPT) test_sample.xlsx; \
	else \
		echo "❌ No test_sample.xlsx file found."; \
		echo "Create a test Excel file named 'test_sample.xlsx' to test."; \
	fi

clean:
	@echo "Cleaning up..."
	rm -rf $(VENV_DIR)
	find . -type d -name "__pycache__" -exec rm -rf {} + 2>/dev/null || true
	find . -type f -name "*.pyc" -delete
	find . -type f -name "*.pyo" -delete
	find . -type d -name "*.egg-info" -exec rm -rf {} + 2>/dev/null || true
	@echo "✓ Cleanup complete!"
