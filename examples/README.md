# 示例

`content.example.json` 是一份 14 页的完整示例（封面 / 目录 / 章节 ×2 / 要点 / 组件 ×6 / 结论 / 图文 / 结尾），可以直接构建，也可以当模板改。

```bash
# 第一遍：出占位版
node scripts/build.mjs examples/content.example.json --out out/example.pptx

# 看渲染缩略图
node scripts/qa.mjs out/example.pptx --render out/example-qa

# 第二遍（可选）：把 out/images/<id>.png 插进去
node scripts/build.mjs examples/content.example.json --out out/example.pptx --images out/images
```

改内容时只需要动 `slides`：换 `title`、换 `component` id、按 `references/components.md` 的槽位表填 `slots`。
