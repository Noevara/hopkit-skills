# draw.io 格式简介与科研路线图写法

## 什么时候选 draw.io，什么时候选 Mermaid？

| 需求 | 推荐格式 | 理由 |
|------|----------|------|
| 快速生成、后期只改文字 | Mermaid | 代码即图，改一行字秒级重渲染 |
| 需要精细控制布局（对齐、间距、字体、颜色） | draw.io | 可视化拖拽，所见即所得 |
| 要和导师来回改版式 | draw.io | 导师也能直接在 draw.io 里拖动、改字 |
| 节点 > 30 个、关系复杂 | draw.io | 手动排版比自动布局更可控 |
| 团队协作修改 | draw.io | diagrams.net 支持在线多人编辑 |
| 与 Mermaid 已有图互通 | draw.io | draw.io 里可以粘贴 Mermaid 代码自动转换 |

总结：**快速出图用 Mermaid，精细排版用 draw.io**。常见做法是先用 Mermaid 把逻辑理顺、通过 `roadmap.mjs check`，再导入 draw.io 精修（见下文「在 draw.io 里导入 Mermaid 图」）。

---

## draw.io XML 格式结构

draw.io 文件是 XML，最外层是 `<mxfile>`，里面是一个或多个 `<diagram>`，每个 diagram 包含一个 `<mxGraphModel>`。核心元素：

```xml
<mxfile>
  <diagram name="路线图">
    <mxGraphModel dx="1422" dy="762" grid="0" gridSize="10"
                  guides="1" tooltips="1" connect="1" arrows="1"
                  fold="1" page="1" pageScale="1" pageWidth="1169"
                  pageHeight="827" math="0" shadow="0">
      <root>
        <mxCell id="0" />                          <!-- 根节点，固定 -->
        <mxCell id="1" parent="0" />               <!-- 默认层，固定 -->

        <!-- 节点和连线写在这里，parent="1" -->

      </root>
    </mxGraphModel>
  </diagram>
</mxfile>
```

每个节点是一个 `<mxCell>`，`vertex="1"` 表示形状，`edge="1"` 表示连线：

```xml
<!-- 矩形节点 -->
<mxCell id="A1" value="研究背景" style="rounded=0;..." vertex="1" parent="1">
  <mxGeometry x="80" y="160" width="120" height="40" as="geometry" />
</mxCell>

<!-- 圆角矩形节点（阶段） -->
<mxCell id="P1" value="第一阶段" style="rounded=1;arcSize=20;..." vertex="1" parent="1">
  <mxGeometry x="40" y="100" width="200" height="50" as="geometry" />
</mxCell>

<!-- 菱形（决策） -->
<mxCell id="D1" value="结果达标？" style="rhombus;..." vertex="1" parent="1">
  <mxGeometry x="320" y="150" width="120" height="60" as="geometry" />
</mxCell>

<!-- 连线 -->
<mxCell id="E1" value="" style="edgeStyle=orthogonalEdgeStyle;..." edge="1"
        source="A1" target="D1" parent="1">
  <mxGeometry relative="1" as="geometry" />
</mxCell>

<!-- 带标签的连线 -->
<mxCell id="E2" value="是" style="edgeStyle=orthogonalEdgeStyle;..." edge="1"
        source="D1" target="F1" parent="1">
  <mxGeometry relative="1" as="geometry" />
</mxCell>
```

---

## 常用 style 参数速查

| 参数 | 说明 | 示例值 |
|------|------|--------|
| `rounded` | 矩形圆角（0/1） | `rounded=1` |
| `arcSize` | 圆角大小（百分比） | `arcSize=20` |
| `fillColor` | 填充色（十六进制） | `fillColor=#E8F1FB` |
| `strokeColor` | 边框色 | `strokeColor=#2B6CB0` |
| `fontColor` | 字体颜色 | `fontColor=#1A365D` |
| `fontSize` | 字号 | `fontSize=12` |
| `fontStyle` | 字重（0=正常，1=粗体） | `fontStyle=1` |
| `rhombus` | 菱形形状 | `shape=rhombus` |
| `dashed` | 虚线边框（0/1） | `dashed=1` |
| `edgeStyle` | 连线样式 | `edgeStyle=orthogonalEdgeStyle` |
| `exitX/exitY` | 连线起点方向（0-1） | `exitX=1;exitY=0.5` |
| `entryX/entryY` | 连线终点方向 | `entryX=0;entryY=0.5` |

---

## 最小可运行示例：5 节点技术路线图

把以下 XML 另存为 `.drawio` 文件，用 draw.io 桌面版或 https://app.diagrams.net 打开。

```xml
<mxfile version="21.0.0">
  <diagram name="技术路线图">
    <mxGraphModel dx="800" dy="600" grid="0" gridSize="10"
                  guides="1" tooltips="1" connect="1" arrows="1"
                  fold="1" page="0" pageScale="1" pageWidth="1169"
                  pageHeight="827" math="0" shadow="0">
      <root>
        <mxCell id="0" />
        <mxCell id="1" parent="0" />

        <!-- 节点 -->
        <mxCell id="A1" value="研究背景" parent="1" vertex="1"
                style="rounded=1;arcSize=30;fillColor=#E8F1FB;strokeColor=#2B6CB0;fontColor=#1A365D;fontSize=13;fontStyle=1;">
          <mxGeometry x="80" y="200" width="140" height="44" as="geometry" />
        </mxCell>

        <mxCell id="B1" value="研究问题" parent="1" vertex="1"
                style="rounded=0;fillColor=#FFFFFF;strokeColor=#4A90D9;fontColor=#1A202C;fontSize=13;">
          <mxGeometry x="300" y="200" width="140" height="44" as="geometry" />
        </mxCell>

        <mxCell id="C1" value="实验达标？" parent="1" vertex="1"
                style="shape=rhombus;fillColor=#FFF4E5;strokeColor=#DD6B20;fontColor=#7B341E;fontSize=12;">
          <mxGeometry x="520" y="188" width="140" height="68" as="geometry" />
        </mxCell>

        <mxCell id="D1" value="结论与创新点" parent="1" vertex="1"
                style="rounded=1;arcSize=30;fillColor=#E6F4EA;strokeColor=#2F855A;fontColor=#1C4532;fontSize=13;fontStyle=1;">
          <mxGeometry x="740" y="200" width="140" height="44" as="geometry" />
        </mxCell>

        <mxCell id="D2" value="优化参数" parent="1" vertex="1"
                style="rounded=0;dashed=1;fillColor=#FFF8F0;strokeColor=#DD6B20;fontColor=#7B341E;fontSize=12;">
          <mxGeometry x="520" y="310" width="140" height="40" as="geometry" />
        </mxCell>

        <!-- 连线 -->
        <mxCell id="E1" value="" edge="1" source="A1" target="B1" parent="1"
                style="edgeStyle=orthogonalEdgeStyle;rounded=0;">
          <mxGeometry relative="1" as="geometry" />
        </mxCell>

        <mxCell id="E2" value="" edge="1" source="B1" target="C1" parent="1"
                style="edgeStyle=orthogonalEdgeStyle;rounded=0;">
          <mxGeometry relative="1" as="geometry" />
        </mxCell>

        <mxCell id="E3" value="是" edge="1" source="C1" target="D1" parent="1"
                style="edgeStyle=orthogonalEdgeStyle;rounded=0;">
          <mxGeometry relative="1" as="geometry" />
        </mxCell>

        <mxCell id="E4" value="否" edge="1" source="C1" target="D2" parent="1"
                style="edgeStyle=orthogonalEdgeStyle;rounded=0;exitX=0.5;exitY=1;entryX=0.5;entryY=1;">
          <mxGeometry relative="1" as="geometry" />
        </mxCell>

        <mxCell id="E5" value="" edge="1" source="D2" target="B1" parent="1"
                style="edgeStyle=orthogonalEdgeStyle;rounded=0;dashed=1;entryX=0.5;entryY=1;">
          <mxGeometry relative="1" as="geometry" />
        </mxCell>

      </root>
    </mxGraphModel>
  </diagram>
</mxfile>
```

---

## 在 draw.io 里导入 Mermaid 图

如果已经有 Mermaid 代码，不需要手写 XML：

1. 打开 draw.io（桌面版或 https://app.diagrams.net）；
2. 菜单「调整图形（Arrange）→ 插入（Insert）→ 高级（Advanced）→ Mermaid」；
3. 粘贴 Mermaid 代码，点「确定」，draw.io 自动转换为可拖拽的图；
4. 再精细调整布局、颜色、字体，然后「文件 → 导出为 PNG / SVG / PDF」。

---

## 导出建议

| 用途 | 推荐格式 | 设置 |
|------|----------|------|
| 插入 Word 论文 | SVG | 「文件 → 导出为 SVG」，勾选「嵌入字体」 |
| 插入 PPT | PNG | 缩放 300%，勾选「透明背景」 |
| 印刷 / 海报 | PDF | 「文件 → 导出为 PDF」 |
| 继续在 draw.io 编辑 | .drawio | 原格式保存 |

---

## 交付前检查

```
node <技能目录>/scripts/roadmap.mjs check 路线图.drawio
```

会检查 id 是否重复、连线两端的节点是否存在、根节点 0 / 1 是否齐全。draw.io 文件不走 render，请在 draw.io 里导出图片。
