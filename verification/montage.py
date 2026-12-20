"""Rasterise each PDF and tile pages into contact sheets for visual review."""
import glob, os, subprocess, sys
from PIL import Image
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(root, "verification", "pages")
os.makedirs(out, exist_ok=True)
for f in glob.glob(os.path.join(out, "*.png")):
    os.remove(f)
for pdf in ["01_Project_Appraisal_Report", "02_Implementation_Plan", "04_Quarterly_Monitoring_Report_Q6", "03_Dashboard"]:
    src = os.path.join(root, "docs", "pdf", pdf + ".pdf")
    if not os.path.exists(src):
        continue
    subprocess.run(["pdftoppm", "-r", "60", "-png", src, os.path.join(out, pdf)], check=True)
    files = sorted(glob.glob(os.path.join(out, pdf + "-*.png")), key=lambda x: int(x.rsplit("-", 1)[1].split(".")[0]))
    for k in range(0, len(files), 6):
        ims = [Image.open(x) for x in files[k:k + 6]]
        w, h = ims[0].size
        M = Image.new("RGB", (3 * w, ((len(ims) + 2) // 3) * h), "white")
        for i, im in enumerate(ims):
            M.paste(im, ((i % 3) * w, (i // 3) * h))
        M.save(os.path.join(out, f"sheet_{pdf}_{k//6+1}.png"))
    for x in files:
        os.remove(x)
print(sorted(os.listdir(out)))
