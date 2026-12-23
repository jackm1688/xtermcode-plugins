# 作者：FanZhen Meng(Ivan)  mail: yzmeng1688@gmail.com
# 代码功能：在目标系统构建自包含文档处理器，并收集运行时许可。
# 开发时间：2026-12-24
# 更新时间：2026-12-24
import importlib.metadata as metadata
from pathlib import Path
import sys
import subprocess
import shutil

output = Path(sys.argv[1]).resolve()
licenses = output / "licenses"
licenses.mkdir(parents=True, exist_ok=True)
source = Path(__file__).with_name("worker.py")
subprocess.run([sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile",
                "--name", "document-processor", "--distpath", str(output),
                "--collect-data", "docx", "--collect-data", "pptx", "--collect-data", "reportlab",
                str(source)], check=True)
# 保留各依赖自己的声明；使用独立目录避免不同软件包的 LICENSE 相互覆盖。
packages = []
for dist in metadata.distributions():
    name = dist.metadata["Name"]
    packages.append(f"{name} {dist.version}")
    for entry in dist.files or ():
        if any(term in entry.name.upper() for term in ("LICENSE", "COPYING", "NOTICE")):
            path = Path(dist.locate_file(entry))
            if path.is_file():
                dest = licenses / name / entry.name
                dest.parent.mkdir(exist_ok=True)
                shutil.copyfile(path, dest)
(licenses / "NOTICE").write_text("XTermCode document processor\n"+"\n".join(sorted(packages))+"\n", encoding="utf-8")
