from openpyxl import Workbook

BASE_URL = "https://aimseducation.com"

countries = [
    ("india", "IN"),
    ("pakistan", "PK"),
    ("ghana", "GH"),
    ("kenya", "KE"),
    ("bangladesh", "BD"),
    ("nigeria", "NG"),
    ("algeria", "DZ"),
    ("uae", "AE"),
]


def clean_path(path):
    path = path.strip()
    if path.startswith("/"):
        path = path[1:]
    if path.endswith("/"):
        path = path[:-1]
    return path


def generate_hreflang(path):
    path = clean_path(path)

    lines = []

    for country, code in countries:
        url = f"{BASE_URL}/{country}/{path}"
        lines.append(
            f'<link rel="alternate" href="{url}" hreflang="en-{code}" />'
        )

    default_url = f"{BASE_URL}/{path}"
    lines.append(
        f'<link rel="alternate" href="{default_url}" hreflang="x-default" />'
    )

    return "\n".join(lines)


def main():
    print("\nEnter slugs line by line (press ENTER on empty line to finish):\n")

    slugs = []

    while True:
        slug = input().strip()
        if slug == "":
            break
        slugs.append(slug)

    if not slugs:
        print("No slugs provided!")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Hreflang Output"

    ws.append(["Slug", "Hreflang Code"])

    for slug in slugs:
        hreflang = generate_hreflang(slug)
        ws.append([slug, hreflang])

    output_file = "hreflang_output.xlsx"
    wb.save(output_file)

    print(f"\n✅ Excel file created: {output_file}\n")


if __name__ == "__main__":
    main()