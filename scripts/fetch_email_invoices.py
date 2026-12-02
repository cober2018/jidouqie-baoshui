"""通过 IMAP 只读拉取指定收票邮箱中的新进项发票附件（.pdf/.ofd/.xml/.zip），
按开票年月自动归档至 <out-dir>/YYYY年/MM月/，并检测仅含下载链接（如诺诺网/百望）的发票邮件。

用法:
  python -I fetch_email_invoices.py --host imap.163.com --user invoices@example.com \\
      --out-dir /path/to/进项发票 --keychain-service my-imap-svc

密码来源（二选一，禁止写入命令行参数或代码）：
  1. --keychain-service <服务名>：在 macOS 上从系统钥匙串读取（security find-generic-password）
  2. --password-env <环境变量名>：从环境变量读取授权码（适用于 Linux/Windows/CI）
"""
import argparse
import email
import hashlib
import imaplib
import io
import json
import os
import re
import subprocess
import sys
import zipfile
from datetime import datetime
from email.header import decode_header
from email.utils import parsedate_to_datetime
from pathlib import Path

ALLOWED_EXTS = {".pdf", ".ofd", ".xml"}
INVOICE_KEYWORDS = ("发票", "电子票", "数电票", "增值税", "通用机打", "行程单", "客票")


def decode_str(val):
    if not val:
        return ""
    parts = []
    for chunk, enc in decode_header(val):
        if isinstance(chunk, bytes):
            parts.append(chunk.decode(enc or "utf-8", errors="replace"))
        else:
            parts.append(chunk)
    return "".join(parts).strip()


def clean_name(s):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", s).strip(" ._")
    return s[:60] or "附件"


def get_password(user, keychain_svc, password_env):
    if keychain_svc:
        r = subprocess.run(
            ["security", "find-generic-password", "-s", keychain_svc, "-a", user, "-w"],
            capture_output=True, text=True,
        )
        if r.returncode != 0 or not r.stdout.strip():
            sys.exit(f"无法从 macOS 钥匙串读取服务 {keychain_svc}（账号 {user}）的授权码：{r.stderr.strip()}")
        return r.stdout.strip()
    if password_env:
        pw = os.environ.get(password_env, "").strip()
        if not pw:
            sys.exit(f"环境变量 {password_env} 未设置或为空")
        return pw
    sys.exit("请提供 --keychain-service 或 --password-env 以安全读取邮箱授权码")


def parse_pdf_meta(data):
    """尝试从电子发票 PDF 提取 (YYYY-MM-DD, 销方名称, 发票号码)。"""
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(data)) as pdf:
            text = "\n".join((p.extract_text() or "") for p in pdf.pages)
    except Exception:
        return None
    no_m = re.search(r"发票号码[：:]\s*(\d{8,20})", text)
    dt_m = re.search(r"开票日期[：:]\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text)
    if not dt_m:
        dt_m = re.search(r"开票日期[：:]\s*(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if not (no_m and dt_m):
        return None
    date_str = f"{dt_m.group(1)}-{int(dt_m.group(2)):02d}-{int(dt_m.group(3)):02d}"
    names = re.findall(r"名称[：:]\s*(\S+)", text)
    seller = names[1] if len(names) > 1 else ""
    return date_str, seller, no_m.group(1)


def save_file(out_root, data, orig_name, fallback_date):
    ext = os.path.splitext(orig_name)[1].lower()
    date_str = fallback_date
    stem = clean_name(os.path.splitext(orig_name)[0])
    if ext == ".pdf":
        meta = parse_pdf_meta(data)
        if meta:
            date_str, seller, inv_no = meta
            tag = clean_name(seller) if seller else stem
            stem = f"{tag}_{inv_no[-8:]}"
    yyyy, mm = date_str[:4], date_str[5:7]
    target_dir = out_root / f"{yyyy}年" / f"{mm}月"
    target_dir.mkdir(parents=True, exist_ok=True)

    digest = hashlib.sha256(data).hexdigest()
    for existing in target_dir.glob(f"*{ext}"):
        if hashlib.sha256(existing.read_bytes()).hexdigest() == digest:
            return None, str(existing.relative_to(out_root))

    candidate = target_dir / f"{date_str}_{stem}{ext}"
    idx = 2
    while candidate.exists():
        candidate = target_dir / f"{date_str}_{stem}_{idx}{ext}"
        idx += 1
    candidate.write_bytes(data)
    return str(candidate.relative_to(out_root)), None


def extract_body_links(msg):
    texts = []
    for part in msg.walk():
        ctype = part.get_content_type()
        if ctype in ("text/plain", "text/html") and not part.get_filename():
            payload = part.get_payload(decode=True)
            if payload:
                charset = part.get_content_charset() or "utf-8"
                texts.append(payload.decode(charset, errors="replace"))
    full = "\n".join(texts)
    urls = re.findall(r'https?://[^\s"\'<>）)]+', full)
    seen = []
    for u in urls:
        u = u.rstrip(".,;)'\"")
        if u not in seen and not any(x in u.lower() for x in (".png", ".jpg", ".gif", ".css", "w3.org")):
            seen.append(u)
    return full, seen[:5]


def main():
    ap = argparse.ArgumentParser(description="从收票邮箱只读拉取新进项发票附件并归档")
    ap.add_argument("--host", required=True, help="IMAP 服务器地址，如 imap.163.com / imap.qq.com")
    ap.add_argument("--port", type=int, default=993, help="IMAP SSL 端口（默认 993）")
    ap.add_argument("--user", required=True, help="收票邮箱账号")
    ap.add_argument("--out-dir", required=True, help="进项发票归档根目录")
    ap.add_argument("--keychain-service", help="macOS 钥匙串服务名")
    ap.add_argument("--password-env", help="存放授权码的环境变量名")
    ap.add_argument("--state-file", help="可选：同步状态文件路径（默认 <out-dir>/.email_sync_state.json）")
    a = ap.parse_args()

    out_root = Path(a.out_dir).resolve()
    out_root.mkdir(parents=True, exist_ok=True)
    state_file = Path(a.state_file).resolve() if a.state_file else (out_root / ".email_sync_state.json")

    state = {"uidvalidity": None, "processed_uids": [], "link_notices": []}
    if state_file.exists():
        try:
            state.update(json.loads(state_file.read_text(encoding="utf-8")))
        except Exception:
            pass

    pw = get_password(a.user, a.keychain_service, a.password_env)
    M = imaplib.IMAP4_SSL(a.host, a.port)
    imaplib.Commands["ID"] = ("AUTH", "NONAUTH")
    M.login(a.user, pw)
    # 网易 163 等邮箱要求发送 IMAP ID 以避免 Unsafe Login 拦截
    try:
        M._simple_command("ID", '("name" "jidouqie-baoshui" "version" "1.0" "vendor" "bookkeeping")')
    except Exception:
        pass

    typ, _ = M.select("INBOX", readonly=True)
    if typ != "OK":
        M.logout()
        sys.exit("无法打开收件箱 INBOX")

    uv_resp = M.response("UIDVALIDITY")[1]
    uidvalidity = uv_resp[0].decode() if uv_resp and uv_resp[0] else ""
    if state.get("uidvalidity") != uidvalidity:
        state = {"uidvalidity": uidvalidity, "processed_uids": [], "link_notices": []}

    done = set(state["processed_uids"])
    _, data = M.uid("search", None, "ALL")
    all_uids = [u.decode() for u in (data[0].split() if data and data[0] else [])]
    new_uids = [u for u in all_uids if u not in done]

    saved, skipped_dup, link_only = [], [], []
    today_fallback = datetime.now().strftime("%Y-%m-%d")
    for uid in new_uids:
        _, msg_data = M.uid("fetch", uid, "(RFC822)")
        if not msg_data or not msg_data[0]:
            continue
        msg = email.message_from_bytes(msg_data[0][1])
        subj = decode_str(msg.get("Subject"))
        sender = decode_str(msg.get("From"))
        try:
            dt = parsedate_to_datetime(msg.get("Date")).strftime("%Y-%m-%d")
        except Exception:
            dt = today_fallback

        found_att = False
        for part in msg.walk():
            fname = decode_str(part.get_filename())
            if not fname:
                continue
            ext = os.path.splitext(fname)[1].lower()
            payload = part.get_payload(decode=True)
            if not payload:
                continue
            if ext in ALLOWED_EXTS:
                found_att = True
                rel, dup = save_file(out_root, payload, fname, dt)
                (saved if rel else skipped_dup).append(rel or dup)
            elif ext == ".zip":
                try:
                    with zipfile.ZipFile(io.BytesIO(payload)) as zf:
                        for zi in zf.infolist():
                            zname = zi.filename
                            try:
                                zname = zname.encode("cp437").decode("gbk")
                            except Exception:
                                pass
                            zbase = os.path.basename(zname)
                            if os.path.splitext(zbase)[1].lower() in ALLOWED_EXTS:
                                found_att = True
                                rel, dup = save_file(out_root, zf.read(zi), zbase, dt)
                                (saved if rel else skipped_dup).append(rel or dup)
                except Exception:
                    pass

        if not found_att:
            body_text, urls = extract_body_links(msg)
            haystack = f"{subj}\n{body_text[:2000]}"
            if any(k in haystack for k in INVOICE_KEYWORDS) and urls:
                item = {"uid": uid, "日期": dt, "发件人": sender, "主题": subj, "链接": urls}
                link_only.append(item)
                state.setdefault("link_notices", []).append(item)

        done.add(uid)

    M.logout()
    state["processed_uids"] = sorted(done, key=lambda x: int(x))
    state_file.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"== 邮箱检查完成 ({a.user})：扫描新邮件 {len(new_uids)} 封（收件箱共 {len(all_uids)} 封）")
    print(f"   新增归档发票文件：{len(saved)} 个")
    for p in saved:
        print(f"   + {p}")
    if skipped_dup:
        print(f"   跳过已存在重复附件：{len(skipped_dup)} 个")
    if link_only:
        print(f"   ⚠️ 发现 {len(link_only)} 封疑似仅含下载链接的发票邮件（无直接附件，需人工点击下载）：")
        for it in link_only:
            print(f"   - [{it['日期']}] {it['主题']} ({it['发件人']}) -> {it['链接'][0]}")


if __name__ == "__main__":
    main()
