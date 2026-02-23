#!/bin/bash

poetry run isort xlsx_json_python tests
poetry run black xlsx_json_python tests

# npx markdownlint-cli2 "**/*.md" "#node_modules" "#.venv"
