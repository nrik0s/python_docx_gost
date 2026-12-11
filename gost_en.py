"""Compatibility entry point; all formatting now lives in gost.py."""

from gost import apply_gost, main, process_document

__all__ = ["apply_gost", "process_document"]

if __name__ == "__main__":
    main()
