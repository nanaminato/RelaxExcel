"""Keep the domain and offline optimizer independent of desktop/Windows dependencies."""
from pathlib import Path
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
edges = {
    "Core": set(),
    "Excel": set(),
    "Application": {"Core", "Excel"},
    "Infrastructure.Windows": {"Application"},
    "App": {"Application", "Infrastructure.Windows"},
    "ExcelTool": {"Excel"},
}
for name, expected in edges.items():
    base = ROOT / ("tools" if name == "ExcelTool" else "src") / f"RelaxExcel.{name}"
    project = ET.parse(base / f"RelaxExcel.{name}.csproj")
    refs = {(base / ref.attrib["Include"]).resolve() for ref in project.iter("ProjectReference")}
    wanted = {ROOT / "src" / f"RelaxExcel.{dep}" / f"RelaxExcel.{dep}.csproj" for dep in expected}
    if refs != wanted:
        raise SystemExit(f"{name}: expected references {expected}, got {refs}")
    if name not in {"App", "Infrastructure.Windows"}:
        if project.findtext("PropertyGroup/TargetFramework") != "net10.0":
            raise SystemExit(f"{name}: keep cross-platform target")
        if any("Avalonia" in p.attrib["Include"] for p in project.iter("PackageReference")):
            raise SystemExit(f"{name}: Avalonia belongs in App")
print("PASS: application, desktop, Windows adapters and OOXML project boundaries")
