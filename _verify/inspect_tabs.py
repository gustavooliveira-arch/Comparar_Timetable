from pathlib import Path

t = Path(
    r".venv/Lib/site-packages/streamlit/static/static/js/index.dZusM_HY.js"
).read_text(encoding="utf-8", errors="ignore")

for needle in ("role:`tablist`", "TabHighlight", "border-bottom:2px", "stTab "):
    i = t.find(needle)
    print("NEEDLE", needle, i)
    if i >= 0:
        print(t[max(0, i - 250) : i + 500].replace("\n", " "))
        print("====")
