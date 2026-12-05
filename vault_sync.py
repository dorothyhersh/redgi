import os, sys, requests, pandas as pd

ROOT = os.environ["VAULT_ROOT"].rstrip("/")
H = {"X-API-Key": os.environ["VAULT_API_KEY"]}

def put(name, data):
    r = requests.put(f"{ROOT}/{name}", data=data, headers=H, timeout=120)
    r.raise_for_status()
    print("uploaded", name, len(data), "bytes")

def get(name):
    r = requests.get(f"{ROOT}/{name}", headers=H, timeout=120)
    return r.content if r.status_code == 200 else None

if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "pull":
        data = get("foodies_data.xlsx")
        if data:
            open("foodies_data.xlsx", "wb").write(data)
            print("pulled workbook from your site")
        else:
            print("no previous workbook found, starting fresh")
    elif cmd == "push":
        put("foodies_data.xlsx", open("foodies_data.xlsx", "rb").read())
        for name, df in pd.read_excel("foodies_data.xlsx", sheet_name=None, dtype=str).items():
            df = df.fillna("")
            put(f"{name.lower()}.csv", df.to_csv(index=False).encode("utf-8-sig"))
            put(f"{name.lower()}.json",
                df.to_json(orient="records", force_ascii=False, indent=1).encode("utf-8"))
    else:
        print("usage: python vault_sync.py pull|push")
        sys.exit(1)
