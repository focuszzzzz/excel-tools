# 阿飞 Excel 专用工具 · 方案 A 设计稿

把整个 `design` 文件夹放到项目根目录（或你方便引用的位置），然后在 Cursor 里用下面的提示词还原界面。

视觉以 PNG 为准，间距、色值和组件细节以 HTML / CSS 为准。不要凭感觉发挥，也不要改四个工具的现有功能和接口。

## 文件对照

| 文件 | 说明 |
| --- | --- |
| `tool-pdd-convert.png` / `.html` | PDD 导入模板转换 |
| `tool-merge-details.png` / `.html` | 多文件合并（商品明细） |
| `tool-tracking-backfill.png` / `.html` | 合并订单单号回填 |
| `tool-split-packs.png` / `.html` | 拆单、生成 PDD 导入模板 |
| `style-a-shared.css` | 颜色、圆角、字体、间距等视觉规范 |
| `img/afei-avatar.png` | 左上角圆形头像 |
| `img/afei-v5-wave.png` | 右下角可交互阿飞（已抠图） |
| `fonts/` | 设计稿用字体（Nunito 等），中文回退系统黑体即可 |

可用浏览器直接打开四个 HTML 查看可缩放的页面稿。截图尺寸为 1512×980（导出为 2x）。

## 视觉规范摘要

- 页面底：`#FFF6EE`，带浅珊瑚 / 浅绿晕染
- 主文字：`#3A2F2A`
- 次要文字：`#7A6458`、`#B39586`
- 强调色：`#C45A32`
- 主按钮：`#FF7A59`
- 浅底 / 侧栏：`#FFF9F4`
- 选中导航：`#FFE8DC`
- 卡片圆角 24px，按钮和标签多为胶囊形
- 字体：Nunito + 系统中文黑体（如「微软雅黑」「苹方」）

## 阿飞形象（已锁定，不要重画）

胖乎乎的卡通男性，头略小、上尖下宽；黑色短发为八二分，分线在他右侧，大边往左梳；浓眉，圆点眼睛，大圆鼻；黑色短袖 Polo；黑色阔腿裤、露脚踝；白色 Air Force 1。

页面里只用两处形象：

1. 左上角圆形头像
2. 右下角可点击伴侣（点击可挥手、换表情和气泡）

不要在拖放区再放一个小人。

各页默认气泡：

- 转换页：把表格交给我吧～ / 点我可以聊聊
- 合并页：多张表也可以一起丢给我～
- 回填页：导出表和原单都给我，我来对单号
- 拆单页：告诉我每包几份，我来帮你拆

## 给 Cursor 的提示词

把 `design/` 放进项目后，将下面整段发给 Cursor（若文件夹不在根目录，改掉路径即可）：

```text
请按 design/ 里的方案 A 设计稿，还原阿飞 Excel 专用工具的四个页面。

对照文件：
- design/tool-pdd-convert.png 与 tool-pdd-convert.html（PDD 导入模板转换）
- design/tool-merge-details.png 与 tool-merge-details.html（多文件合并）
- design/tool-tracking-backfill.png 与 tool-tracking-backfill.html（合并订单单号回填）
- design/tool-split-packs.png 与 tool-split-packs.html（拆单、生成 PDD 导入模板）
- design/img/afei-avatar.png（左上角头像）
- design/img/afei-v5-wave.png（右下角可交互阿飞）
- design/style-a-shared.css（颜色、圆角、字体等视觉规范）

要求：
1. 只改视觉和页面结构，四个工具的现有功能、接口和列映射不要改。
2. 以 PNG 为视觉标准，以 HTML/CSS 为间距、色值和组件细节的依据，不要凭感觉发挥。
3. 保留左侧工具导航、列映射表、步骤条、处理规则、拖放上传和主按钮；单号回填页保持两个上传区并排；拆单页保留「每包最多份数」步进器。
4. 右下角放可点击的阿飞，点击可挥手、换表情和气泡，不要在拖放区再放一个小人。
5. 改完后按这四张 PNG 逐页对照，把颜色、字号、间距和阿飞位置的差异列出来并修掉。
```
