"""Independent OpenSSL CMS generation for explicit PDF recipients. Local ephemeral keys only."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import tempfile

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric import ec

import test_pdf as core
from test_key_agreement import make_cert, public


def compare(openssl):
    results = []
    with tempfile.TemporaryDirectory() as name:
        work = Path(name)
        def run(*cmd, data=None):
            return subprocess.run([openssl, *cmd], cwd=work, input=data, capture_output=True, timeout=30)
        version = run("version").stdout.decode().strip()
        for curve in (ec.SECP256R1(), ec.SECP384R1(), ec.SECP521R1(), None):
            cert, key = make_cert(curve)
            (work / "cert.pem").write_bytes(cert.public_bytes(serialization.Encoding.PEM))
            (work / "key.pem").write_bytes(key.private_bytes(serialization.Encoding.PEM,
                serialization.PrivateFormat.PKCS8, serialization.NoEncryption()))
            env = dict(os.environ, FREESLATE_PDF_CERT_PEM=str(work / "cert.pem"),
                       FREESLATE_PDF_KEY_PEM=str(work / "key.pem"))
            for key_id in (False, True):
                for i, cipher in enumerate(["aes-128-cbc", "aes-192-cbc", "aes-256-cbc", "des-ede3-cbc"]):
                    flags = ["-keyid"] if key_id else []
                    flags += ["-recip", "cert.pem"]
                    if curve:
                        flags += ["-keyopt", "ecdh_kdf_md:" + ("sha256", "sha384", "sha512", "sha1")[i]]
                    elif key_id:
                        flags += ["-keyopt", "rsa_padding_mode:oaep", "-keyopt", "rsa_oaep_md:sha256"]
                    def wrap(_, plain):
                        proc = run("cms", "-encrypt", "-binary", "-outform", "DER", "-" + cipher, *flags, data=plain)
                        if proc.returncode:
                            raise RuntimeError(proc.stderr.decode(errors="replace")[:300])
                        check = run("cms", "-decrypt", "-binary", "-inform", "DER", "-recip", "cert.pem",
                                    "-inkey", "key.pem", data=proc.stdout)
                        if check.returncode or check.stdout != plain:
                            raise RuntimeError("Independent CMS control failed")
                        return proc.stdout
                    test = public(cert, wrap)
                    path = work / "test.pdf"
                    path.write_bytes(test)
                    proc = subprocess.run([*core.CHECK, "render", path, work, "72", "1"], env=env, capture_output=True, timeout=30)
                    success = False
                    if proc.returncode == 0:
                        info = json.loads(proc.stdout)
                        with core.Image.open(work / "page-1.png") as image:
                            success = (image.convert("RGB").getpixel((60, 45)) == (255, 0, 0) and
                                       info["Permissions"] == -4 and info["AccessRights"]["CanCopy"])
                    message = proc.stderr.decode(errors="replace").splitlines()
                    results.append(dict(key=curve.name if curve else "RSA", keyId=key_id, cipher=cipher, success=success,
                                        failure=message[0].split(": ", 1)[-1][:160] if message else None))
    return dict(openssl=version, total=len(results), passed=sum(r["success"] for r in results), cases=results)


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--openssl", default="openssl")
    cli.add_argument("--out", type=Path, required=True)
    parsed = cli.parse_args()
    summary = compare(parsed.openssl)
    parsed.out.write_text(json.dumps(summary, indent=2) + "\n", encoding="utf-8")
    print(summary["openssl"], summary["passed"], "of", summary["total"])
    print(sorted(set(r["failure"] for r in summary["cases"] if r["failure"])))
    raise SystemExit(0 if summary["total"] == summary["passed"] else 1)
