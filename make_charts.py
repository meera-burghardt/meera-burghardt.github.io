import json
import pathlib

folder = pathlib.Path("final_project/charts")
names = sorted(p.name for p in folder.glob("*.json") if p.name != "charts.json")
(folder / "charts.json").write_text(json.dumps(names, indent=2))
print(f"Wrote {len(names)} charts to {folder / 'charts.json'}")