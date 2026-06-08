from __future__ import annotations

from pathlib import Path


class PathPolicyError(ValueError):
    pass


def safe_resolve(path: str | Path, allowed_roots: list[Path] | None = None) -> Path:
    """Resolve a path and optionally require it to be inside allowed roots."""

    p = Path(path).expanduser().resolve()
    if not allowed_roots:
        return p
    roots = [root.expanduser().resolve() for root in allowed_roots]
    if not any(p == root or root in p.parents for root in roots):
        raise PathPolicyError(f"Path is outside allowed roots: {p}")
    return p


def safe_output_path(path: str | Path, allowed_roots: list[Path] | None = None) -> Path:
    """Resolve an output path and validate its parent directory."""

    p = Path(path).expanduser()
    resolved_parent = p.parent.resolve()
    if allowed_roots:
        roots = [root.expanduser().resolve() for root in allowed_roots]
        if not any(resolved_parent == root or root in resolved_parent.parents for root in roots):
            raise PathPolicyError(f"Output path is outside allowed roots: {p}")
    return p.resolve()

