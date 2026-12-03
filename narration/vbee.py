import json, os, time, urllib.request
APP_ID = os.environ["VBEE_APP_ID"]; TOKEN = os.environ["VBEE_TOKEN"]; VOICE = os.environ["VBEE_VOICE"]
BASE = "https://vbee.vn/api/v1/tts"
HDR = {"Authorization": f"Bearer {TOKEN}", "Content-Type": "application/json"}
def submit(text, speed=1.0):
    body = {"app_id": APP_ID, "response_type": "indirect", "callback_url": "https://example.com/vbee-callback",
            "input_text": text, "voice_code": VOICE, "audio_type": "mp3", "bitrate": 128, "speed_rate": str(speed)}
    r = json.load(urllib.request.urlopen(urllib.request.Request(BASE, json.dumps(body).encode(), HDR, method="POST"), timeout=60))
    return r["result"]["request_id"]
def poll(rid, timeout=300):
    t0 = time.time()
    while time.time() - t0 < timeout:
        r = json.load(urllib.request.urlopen(urllib.request.Request(f"{BASE}/{rid}", headers=HDR), timeout=60))["result"]
        if r.get("audio_link"): return r["audio_link"]
        if str(r.get("status", "")).upper() in ("FAILURE", "FAILED", "ERROR"): raise RuntimeError(r)
        time.sleep(3)
    raise TimeoutError(rid)
def download(url, out): urllib.request.urlretrieve(url, out)
