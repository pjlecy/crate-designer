"""Headless pure-Python shipping crate and pallet engineering engine (Rev AF parity)."""
from __future__ import annotations

from .engine import apply_test_overrides, design_crate
from .io_export import build_placement_rows, job_to_dict, load_job_json, save_job_json, write_placement_csv
from .models import CrateDesign, JobSpec, ShopConfig, StockCatalog
from .validation import validate_inputs

__all__ = [
    "CrateDesign",
    "JobSpec",
    "ShopConfig",
    "StockCatalog",
    "apply_test_overrides",
    "build_placement_rows",
    "design_crate",
    "job_to_dict",
    "load_job_json",
    "save_job_json",
    "validate_inputs",
    "write_placement_csv",
]
