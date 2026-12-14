## 改了什么 / 为什么

## 类型

- [ ] 修脚本 bug（行为变了）
- [ ] 加/改判据（名册）
- [ ] 改文档（references / SKILL.md）
- [ ] 可移植性（新平台、新通道、环境变量）

## 自查

```
python scripts/docwk.py selftest
python scripts/docwk.py lint
python scripts/docwk.py regress --full
```

把三条的输出贴在上面（`regress` 至少贴 `---- 名册 cells=… 绿=… 红=… 跳过=…` 那行）。

- [ ] 改的是框架/路由/入口 → 已附改前改后两份 `regress --full`
- [ ] 没写死任何机器路径（新依赖走 `DOC_WORK_*` 或探测）
- [ ] 没带进真实项目名、人名、个案数值
