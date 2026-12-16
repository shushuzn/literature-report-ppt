# 占位素材（禁止交付）

这里的 4 张照片是图库图（Pexels License），只为让示例课件看得出「图放在哪、
多大、图注多长」。**它们不是论文里的图，一张都不许进真实汇报。**

- 模板 `content.yaml` 里写着 `demo: true`，插件的配图溯源门禁会放行这 4 张，
  并在生成时打印「占位素材（仅示例，不得交付）」。
- 一旦删掉 `demo: true`（自己项目必删），这 4 张会立刻被拦，报「占位素材，
  禁止直接使用」。
- 换个文件名复制出去也拦得住：门禁同时比对内容指纹。

换成原文图：

```bash
# 看原文有几页、每页什么内容
python tools/extract_figures.py projects/<项目>/content.yaml --inspect
# 按坐标裁出，并自动写进 figs/sources.yaml
python tools/extract_figures.py projects/<项目>/content.yaml \
    --page 4 --box 305,120,585,330 --ref "Fig. 3b" --name fig3b.png
```

## 授权

| 文件 | 来源 | 作者 |
| --- | --- | --- |
| cover_art.jpg | Pexels 27459464 | Landiva Weber |
| sample_tall.jpg | Pexels 3825414 | R F / RF._.studio |
| sample_wide.jpg | Pexels 3735709 | RF._.studio |
| sample_wide2.jpg | Pexels 3825573 | R F |

Pexels License：可免费使用与修改，不要求署名，不得原样转售。仅作版式占位。
