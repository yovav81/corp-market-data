"""Probe: run short/maya_events.py exactly as the nightly workflow will, on a copy of data/short. Output: probe_out/*"""
import shutil, subprocess, sys, pathlib
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); (OUT / "short").mkdir(parents=True, exist_ok=True)
root = pathlib.Path(__file__).resolve().parent.parent
shutil.copy(root / "data/short/bond_terms.csv", OUT / "short/bond_terms.csv")
r = subprocess.run([sys.executable, str(root / "short/maya_events.py"), str(OUT)], capture_output=True, text=True)
(OUT / "run.txt").write_text(f"rc={r.returncode}\n{r.stdout[-5000:]}\n{r.stderr[-5000:]}", encoding="utf-8")
print(r.stdout[-3000:], r.stderr[-3000:])
