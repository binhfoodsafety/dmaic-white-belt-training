import json, os, subprocess, sys
sys.path.insert(0, ".")
sys.path.insert(1, os.path.dirname(os.path.abspath(__file__)))
from vbee import submit, poll, download
from narration import N
for i, txt in sorted(N.items()):
    f = f"s{i:02d}.mp3"
    if os.path.exists(f): continue
    import time
    for k in range(5):
        try:
            download(poll(submit(txt)), f); print("ok", f, flush=True); break
        except Exception as e:
            print("retry", f, k, e, flush=True); time.sleep(10 * (k + 1))
    else:
        raise SystemExit("failed " + f)
dur = {}
for i in N:
    out = subprocess.run(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", f"s{i:02d}.mp3"], capture_output=True, text=True).stdout.strip()
    dur[str(i)] = round(float(out), 2)
json.dump(dur, open("durations.json", "w"), indent=1); print(dur, sum(dur.values()))
