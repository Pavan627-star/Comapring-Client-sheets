import csv

# Input and output file paths
src = r"C:\Users\Mansi\Downloads\64635143de632b001e2b6df5 - 64635143de632b001e2b6df5.csv.csv"
dst = r"C:\Users\Mansi\Downloads\64635143de632b001e2b6df5 - updated.csv"


def new_id(val):
    """Change the class code (first 2 chars) of an _id.

    24 -> 23   e.g. 240033004001 -> 230033004001
    26 -> 25   e.g. 260129004003 -> 250129004003
    Everything else is returned unchanged.
    """
    s = str(val).strip()
    if s.startswith("24"):
        return "23" + s[2:]
    if s.startswith("26"):
        return "25" + s[2:]
    return s


def main():
    count_24 = count_26 = 0

    with open(src, newline="", encoding="utf-8-sig") as f_in:
        reader = csv.reader(f_in)
        header = next(reader)
        id_idx = header.index("_id")
        rows = list(reader)

    out_header = header + ["new_id"]
    out_rows = []
    for row in rows:
        orig = row[id_idx]
        out_rows.append(row + [new_id(orig)])
        if orig.strip().startswith("24"):
            count_24 += 1
        elif orig.strip().startswith("26"):
            count_26 += 1

    with open(dst, "w", newline="", encoding="utf-8-sig") as f_out:
        writer = csv.writer(f_out)
        writer.writerow(out_header)
        writer.writerows(out_rows)

    print(f"Total rows: {len(rows)}")
    print(f"Changed 24->23: {count_24}")
    print(f"Changed 26->25: {count_26}")
    print(f"Output: {dst}")


if __name__ == "__main__":
    main()
