"""Stamp exact GitHub owner & repo name into Cloud Manifest, Sitemap, Robots, and README."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def main() -> None:
    if len(sys.argv) < 3:
        print("Usage: python scripts/set_repo_url.py <github_owner> <repo_name>")
        sys.exit(1)

    owner = sys.argv[1].strip()
    repo = sys.argv[2].strip()
    origin = f"https://{owner.lower()}.github.io"
    base_url = f"{origin}/{repo}"
    repo_url = f"https://github.com/{owner}/{repo}"

    targets = [
        ROOT / "addin" / "manifest.cloud.xml",
        ROOT / "frontend" / "robots.txt",
        ROOT / "frontend" / "sitemap.xml",
        ROOT / "README.md",
    ]

    for path in targets:
        if not path.exists():
            continue
        text = path.read_text(encoding="utf-8")
        updated = (
            text.replace("__SITE_BASE_URL__", base_url)
            .replace("__SITE_ORIGIN__", origin)
            .replace("__GITHUB_REPO_URL__", repo_url)
            .replace("__GITHUB_OWNER__", owner)
            .replace("__GITHUB_REPO__", repo)
        )
        path.write_text(updated, encoding="utf-8")
        print(f"Updated {path.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
