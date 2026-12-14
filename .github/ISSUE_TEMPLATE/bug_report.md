---
name: 脚本判据有问题
about: 某条命令的断言/退出码/输出与文档不符
labels: bug
---

**先跑这条**：`python scripts/docwk.py doctor`，把输出整段贴上来（它决定该走哪条通道）。

**现象**
做了什么、期望什么、实际得到什么。

**复现命令**
```
python scripts/docwk.py check <文件> 
```

**完整输出**（尤其 `unrecognized` / `FAIL` / `WARN` 行与退出码）
```

```

**环境**
- 系统：Windows / macOS / Linux（版本）
- Microsoft Office：有无、版本；LibreOffice：有无、版本
- Python：`python -V`；`pip list` 里与本技能相关的包版本
