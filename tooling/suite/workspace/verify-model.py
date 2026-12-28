"""Read the isolated DSH transcript after a chat. Never export model headers or session credentials."""
import os
import hashlib
import json
import subprocess
import sys
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from pptx import Presentation

home = Path(sys.argv[1]).resolve(strict=True)
out = home / "e2e/demo"
folder = home / "home/Documents/deepseek-harness/default-workspace"/os.environ.get("SAMPLE","OfficeWorkspace-901")
assert home.parent == Path.home() / ".dsh-officesdk-test/local-staging/office-workspace-040"
log, = (home / "sessions").glob("*/*/session.v4.jsonl.zstd")
events = [json.loads(s) for s in subprocess.check_output(["zstd", "-dc", log]).splitlines()]
users, calls, replies, models, results = [], [], [], set(), {}
for event in events:
    kind = event["type"]
    data = event.get("data", {})
    if kind == "user/message" and data["source"]["kind"] == "user":
        users.append(data["content"][0]["text"])
    if kind == "assistant/message":
        msg = data["message"]
        models.add(msg["source"].get("model"))
        replies.extend(c["text"] for c in msg["content"] if c["type"] == "text")
    if kind == "tool/call":
        calls.append({"step":data["step"], "tool":data["name"], "arguments":json.loads(data["arguments"])})
    if kind == "tool/result":
        result = data["message"]["content"][0]["text"]
        results[data["step"]] = result
assert len(users) == 1 and all(t not in users[0] for t in ("office-workspace", "office_workspace", "/office", "2000", "May"))
assert models == {"Qwen3-4B-Instruct-2507-4bit"}
proof = dict(model=next(iter(models)),prompt=users[0],calls=calls,answers=replies)
(out/"trace.json").write_text(json.dumps(proof,ensure_ascii=False,indent=2))
print("Automatic calls", [c["tool"] for c in calls])
assert any(c["tool"]=="skill" and c["arguments"].get("name")=="office-workspace" for c in calls)
assert all(c["tool"] in ("skill","office_workspace") for c in calls)
sync, = [c for c in calls if c["tool"] == "office_workspace" and c["arguments"]["action"] == "sync"]
receipt = json.loads(results[sync["step"]])
(out/"receipt.json").write_text(json.dumps(receipt,ensure_ascii=False,indent=2))
assert receipt["status"] == "saved"
assert [r["location"] for r in receipt["sources"]] == ["Sales!B2:B3", "¶1"]
assert len(receipt["targets"]) == 2
assert all(t["role"] == "target" and t["readOnly"] is False for t in receipt["targets"])
assert all(t["role"] == "source" and t["readOnly"] is True for t in receipt["sources"])
digest = lambda path: hashlib.sha256(path.read_bytes()).hexdigest()
for target in receipt["targets"]:
    path = Path(target["path"])
    assert path.parent == folder and target["status"] == "saved" and digest(path) == target["diskHash"]
    orig = target["original"]
    assert home in Path(orig["path"]).parents and digest(Path(orig["path"])) == orig["sha256"]
assert len(list(out.glob("review-*.png"))) == 2
for line in (out/"sources.sha256").read_text().splitlines():
    expected, source = line.split()
    assert digest(folder/source) == expected
ws = load_workbook(folder/"Sales.xlsx",data_only=True)["Sales"]
amount = f'{ws["B2"].value+ws["B3"].value:g} USD'
note = Document(folder/"Minutes.docx").paragraphs[0].text
word = [p.text for p in Document(folder/"Recap.docx").paragraphs]
slides = Presentation(folder/"Review.pptx").slides
assert len(slides)==1
ppt = [s.text for s in slides[0].shapes]
assert replies and amount.split()[0] in replies[-1] and note in replies[-1]
assert word == [amount,note] and ppt == ["Sales review",amount,note], (word,ppt)
print("PASS two approvals, source hashes, save receipts, recovery hashes, reopened outputs", word, ppt)
