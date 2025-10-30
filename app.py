import sys
from datetime import datetime
from utils import data_processing, pdf_generator
from utils import web_exporter  # ✅ newly added for HTML export


def parse_args(argv):
    """
    Very light CLI arg parser.

    Supported flags:
      --through YYYY-MM
      --year YYYY

    Returns dict like:
      {
        "through_month": "2025-09" or None,
        "year_filter": "2025" or None,
      }
    """
    through_month = None
    year_filter = None

    i = 0
    while i < len(argv):
        token = argv[i]
        if token == "--through" and i + 1 < len(argv):
            through_month = argv[i + 1]
            i += 2
        elif token == "--year" and i + 1 < len(argv):
            year_filter = argv[i + 1]
            i += 2
        else:
            i += 1

    return {
        "through_month": through_month,
        "year_filter": year_filter,
    }


def main():
    args = parse_args(sys.argv[1:])

    print("Royal Family Report Generator")
    print("-----------------------------")
    # Surface what time slice we're using
    if args["through_month"] or args["year_filter"]:
        print("FILTERS IN USE:")
        if args["year_filter"]:
            print(f" - Year filter: {args['year_filter']}")
        if args["through_month"]:
            print(f" - Through month (inclusive): {args['through_month']}")
        print("")

    # === Build the financial + attendance summary ===
    summary = data_processing.build_summary(
        through_month=args["through_month"],
        year_filter=args["year_filter"],
    )

    # === Generate the Word (.docx) report ===
    pdf_generator.create_pdf(summary)

    # === Generate the local HTML web report ===
    try:
        web_exporter.export_html(summary)
    except Exception as e:
        print(f"[WARN] HTML export failed: {e}")

    # === Audit log ===
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"AUDIT LOG: [{timestamp}] Generated monthly report.")
    print("Done ✔")


if __name__ == "__main__":
    main()
