def parse_table_markdown(content: str):
    lines = [ln.strip() for ln in content.strip().split("\n") if ln.strip()]
    if not lines or not lines[0].startswith("|"):
        return [], []

    headers = [c.strip() for c in lines[0].split("|")[1:-1]]

    rows = []
    for line in lines[1:]:
        if not line.startswith("|"):
            continue
        if line.replace("|", "").replace("-", "").strip() == "":
            continue
        cells = [c.strip() for c in line.split("|")[1:]]
        if not any(cells):
            continue
        while len(cells) < len(headers):
            cells.append("")
        rows.append(cells[:len(headers)])

    return headers, rows
