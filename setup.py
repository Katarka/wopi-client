#!/usr/bin/env python3
"""setup.py — совместимость с setuptools/pybuild (метаданные в pyproject.toml)."""
from setuptools import setup, find_packages

setup(
    name="wopi-client",
    version="1.0.0",
    package_dir={"": "src"},
    packages=find_packages(where="src"),
    entry_points={"console_scripts": ["wopi-client = wopi_client.app:main"]},
)
