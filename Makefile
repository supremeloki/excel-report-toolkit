.PHONY: install test lint

install:
	python -m pip install -e . pytest openpyxl

test:
	PYTHONPATH=src python -m pytest -q

lint:
	python -m compileall -q src
