**中文** · [English](README.en.md)

# 讲课替身（Lecture Twin）

一个把普通材料变成"能自己讲课的 PPT"的 AI Agent 技能（Skill）。

提供一份文档、网页或数据，它替你完成整条链路：排版生成演示文稿 → 为每一页撰写口播讲稿 → **用你本人的声音**生成旁白 → 把音频嵌入 PPT。放映时进入每页自动播放讲解，讲完自动翻页——观众只需点一次"从头开始"，就能看完一场由"你的声音"完成的完整汇报。

## 它做什么

1. **定结构**：从材料中提炼主线（问题—方法—结果—结论），落成页级大纲
2. **生成 PPT**：16:9 本地 `.pptx`，六种版式（封面 / 章节 / 要点 / 图文 / 引用 / 结尾），中英文字体分别设置，自动检测文字溢出
3. **写讲稿**：按 240–300 字/分钟的口播节奏逐页撰写，写入演讲者备注
4. **你的声音**：取 30–60 秒本人录音作为音色参考，逐页生成旁白，多人多页保持同一音色
5. **嵌入**：音频转 16 kHz 单声道嵌入文件内部，设置"进入即播 + 读完自动翻页"，逐页自动校验

产出的 `.pptx` 自包含——拷给任何人、任何 PowerPoint 2013+/WPS 都能直接放映有声讲解。

## 快速开始

```bash
pip install python-pptx lxml mutagen

# 1. 写大纲（参考 assets/outline.example.json）
python3 scripts/build_deck.py outline.json -o deck.pptx

# 2. 逐页生成旁白，按页码命名放入 audio/（01.wav, 02.wav ...）

# 3. 嵌入：自动播放 + 自动翻页 + 讲稿写入备注
python3 scripts/embed_narration.py deck.pptx --audio-dir audio --script script.json -o deck_narrated.pptx
```

`embed_narration.py` 常用参数：

| 参数 | 作用 |
| --- | --- |
| `--show-icon` | 页面右下角显示小喇叭，可手动点播 |
| `--no-auto-advance` | 只自动播放，不自动翻页 |
| `--gap 1.5` | 调整翻页前留白（默认 0.8 秒） |
| `--raw-audio` | 不压缩，保留原始采样率 |
| `--dry-run` | 只看页码匹配与总时长，不写文件 |

## 目录结构

```
lecture-twin/
├── SKILL.md                      # 技能主文件：触发条件 + 七步工作流
├── README.md / README.en.md      # 中英文说明
├── scripts/
│   ├── build_deck.py             # JSON 大纲 → 16:9 本地 pptx
│   └── embed_narration.py        # 旁白嵌入：自动播放 / 自动翻页 / 备注
├── references/
│   ├── script-writing.md         # 讲稿写作规范（语速、字数、范例）
│   └── pptx-audio.md             # 嵌入原理、兼容性矩阵与排障清单
└── assets/
    ├── icon.svg                  # 技能图标（矢量版）
    ├── icon.png                  # 512×512 图标（商店上架用）
    └── outline.example.json      # 大纲格式示例
```

## 兼容性

| 环境 | 自动播放 | 自动翻页 |
| --- | --- | --- |
| PowerPoint 2013+（Windows/macOS） | ✅ | ✅ |
| WPS 演示 | ✅ | 随版本有差异 |
| Keynote | 可手动点播 | ❌ |
| 网页版 Office | ❌ | ❌ |

## 背景

本技能在 [Doubao（豆包）办公模式](https://www.doubao.com/) 的 Skill 体系下开发并实测：以一份 325 段的博士开题报告为输入，13 页幻灯片 + 13 段本人音色旁白，成片总长 9 分 48 秒，一次点击完整放映。

## License

MIT
