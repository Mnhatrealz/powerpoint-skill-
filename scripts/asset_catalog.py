import argparse
import json
import os
from collections import Counter

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CATALOG_PATH = os.path.join(REPO_ROOT, "assets", "catalog.json")


def load_catalog():
    with open(CATALOG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def search_assets(query=None, category=None, style=None, limit=20):
    items = load_catalog()
    terms = [t.strip().lower() for t in (query or "").split() if t.strip()]
    results = []
    for item in items:
        if category and item.get("category") != category:
            continue
        if style and item.get("style") != style:
            continue
        if terms:
            haystack = " ".join([item.get("id", ""), item.get("name", ""), item.get("category", "")] + item.get("tags", [])).lower()
            score = sum(1 for t in terms if t in haystack)
            if score == 0:
                continue
            results.append((score, item))
        else:
            results.append((1, item))
    results.sort(key=lambda x: (-x[0], x[1]["id"]))
    return [x[1] for x in results[:limit]]


def main():
    parser = argparse.ArgumentParser(description="Search & inspect the 1,135+ Retro Classroom & OpenMoji asset catalog.")
    parser.add_argument("--query", "-q", help="Space-separated search keywords (e.g. 'school shield book')")
    parser.add_argument("--category", "-c", help="Filter by category")
    parser.add_argument("--style", "-s", help="Filter by style ('retro-classroom-ink' or 'openmoji-flat-ink')")
    parser.add_argument("--limit", "-n", type=int, default=20, help="Max results")
    parser.add_argument("--stats", action="store_true", help="Print summary statistics by category and license")
    args = parser.parse_args()

    items = load_catalog()
    if args.stats:
        print(f"Total assets: {len(items)}")
        print("\nBy style:")
        for k, v in Counter(x.get("style") for x in items).most_common():
            print(f"  {k}: {v}")
        print("\nBy category:")
        for k, v in Counter(x.get("category") for x in items).most_common():
            print(f"  {k}: {v}")
        print("\nBy license:")
        for k, v in Counter(x.get("license") for x in items).most_common():
            print(f"  {k}: {v}")
        return

    hits = search_assets(args.query, args.category, args.style, args.limit)
    print(f"Found {len(hits)} matching asset(s):")
    for it in hits:
        print(f"  {it['id']:28s} | {it['category']:24s} | {it['name']} -> {it['path']}")


if __name__ == "__main__":
    main()
