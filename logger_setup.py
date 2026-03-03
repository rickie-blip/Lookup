"""Centralized logging setup."""

import logging


def setup_logging() -> None:
    """Configure application logging format and level."""
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
