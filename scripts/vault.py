"""Keep the scorecard figures encrypted on GitHub.

The repository and the website are public, so every data file is stored encrypted (AES-256-GCM). The key is the
repository secret SCORECARD_KEY (32 random bytes, base64url). The same key sits in a hidden measure in the DASHBOARD
Power BI model; when a viewer signs in, the report's master visual hands it to the website, which decrypts the files
in the browser. Nobody without access to that report can read the figures.

File format: the text "SCV1." followed by base64 of (12 byte nonce + ciphertext + 16 byte tag).

Usage (in the GitHub workflow, around the other scripts):
  python -I scripts/vault.py open    decrypt every data/**/*.enc to the plain file next to it (keeps the .enc)
  python -I scripts/vault.py seal    encrypt every plain data file, then delete the plain copies.
                                     A file whose content did not change keeps its old .enc, so nothing is committed.
  python -I scripts/vault.py newkey  print a new random key
Plain data files never reach git: .gitignore excludes them.
"""
import base64, os, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data")
MAGIC = b"SCV1."
KEEP_PLAIN = {"_fp.json", "_fp.xml"}  # fingerprints only; Power Automate reads them without a key
OPENED = os.path.join(DATA, ".vault-opened")  # files decrypted by the last "open" (never committed)


def b64url_dec(s):
    s = s.strip()
    return base64.urlsafe_b64decode(s + "=" * (-len(s) % 4))


def key():
    k = os.environ.get("SCORECARD_KEY", "")
    if not k:
        sys.exit("SCORECARD_KEY is not set")
    k = b64url_dec(k)
    if len(k) != 32:
        sys.exit("SCORECARD_KEY must be 32 bytes")
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    return AESGCM(k)


def enc(g, plain):
    n = os.urandom(12)
    return MAGIC + base64.b64encode(n + g.encrypt(n, plain, None))


def dec(g, blob):
    if not blob.startswith(MAGIC):
        raise ValueError("not a vault file")
    raw = base64.b64decode(blob[len(MAGIC):])
    return g.decrypt(raw[:12], raw[12:], None)


def sensitive(path):
    """Plain files that must be stored encrypted."""
    rel = os.path.relpath(path, DATA).replace(os.sep, "/")
    if rel in ("scorecard.txt", "detailed.txt"):
        return True
    return rel.startswith("excel/") and rel.endswith(".json") and os.path.basename(rel) not in KEEP_PLAIN


def walk():
    for d, _, fs in os.walk(DATA):
        for f in fs:
            if f == ".vault-opened":
                continue
            yield os.path.join(d, f)


def do_open():
    g, done = key(), []
    for p in list(walk()):
        if p.endswith(".enc"):
            with open(p, "rb") as f:
                plain = dec(g, f.read())
            with open(p[:-4], "wb") as f:
                f.write(plain)
            done.append(os.path.relpath(p, DATA))
    with open(OPENED, "w", encoding="utf-8") as f:
        f.write("\n".join(done))
    print("opened", len(done), "files")


def do_seal():
    g, made, kept, gone = key(), 0, 0, 0
    files = list(walk())
    plains = [p for p in files if not p.endswith(".enc") and sensitive(p)]
    for p in plains:
        with open(p, "rb") as f:
            plain = f.read()
        e = p + ".enc"
        same = False
        if os.path.exists(e):
            try:
                with open(e, "rb") as f:
                    same = dec(g, f.read()) == plain
            except Exception:
                same = False
        if same:
            kept += 1
        else:
            with open(e, "wb") as f:
                f.write(enc(g, plain))
            made += 1
    # an encrypted file that "open" decrypted in this run, and whose plain copy a later step removed
    # (a finished chunk folder, a dropped sheet), goes too. Without "open" first, no encrypted file is ever removed.
    opened = []
    if os.path.exists(OPENED):
        with open(OPENED, encoding="utf-8") as f:
            opened = [x for x in f.read().split("\n") if x]
        os.remove(OPENED)
    for rel in opened:
        e = os.path.join(DATA, rel)
        if os.path.exists(e) and not os.path.exists(e[:-4]):
            os.remove(e)
            gone += 1
    for p in plains:
        os.remove(p)
    print("sealed: %d new, %d unchanged, %d removed" % (made, kept, gone))


def newkey():
    print(base64.urlsafe_b64encode(os.urandom(32)).decode().rstrip("="))


if __name__ == "__main__":
    {"open": do_open, "seal": do_seal, "newkey": newkey}[sys.argv[1]]()
