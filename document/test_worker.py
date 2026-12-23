# 作者：FanZhen Meng(Ivan)  mail: yzmeng1688@gmail.com
# 代码功能：通过实际可执行入口验证文档格式、中文管道和更新结果。
# 开发时间：2026-12-24
# 更新时间：2026-12-24
import base64
import json
import os
from pathlib import Path
import subprocess
import sys

executable = Path(sys.argv[1]).resolve()
output = Path(sys.argv[2])
output.mkdir(parents=True, exist_ok=True)


def invoke(kind, action, source="", content="", before=""):
    request = dict(kind=kind, action=action, source=source, content=content, before=before)
    data = json.dumps(request, ensure_ascii=False).encode("utf-8")
    process = subprocess.run([str(executable)], input=data, stdout=subprocess.PIPE,
                             env={**os.environ, "PYTHONIOENCODING": "ascii"}, check=True, timeout=60)
    return json.loads(process.stdout)


for kind in ("docx", "xlsx", "pptx", "pdf"):
    source = invoke(kind, "create", content="跨平台验收\n第一周进展")
    assert "第一周进展" in invoke(kind, "read", source)
    updated = invoke(kind, "update", source, "第二周进展", "第一周进展")
    assert "第二周进展" in invoke(kind, "read", updated)
    (output / ("sample." + kind)).write_bytes(base64.b64decode(updated, validate=True))
    print(kind, "OK", flush=True)
