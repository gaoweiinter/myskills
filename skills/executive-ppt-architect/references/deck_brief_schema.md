# Deck Brief Schema for Script-Based PPT Generation

Use this schema when running `scripts/build_exec_deck.py`.

## Minimal JSON

```json
{
  "title": "erp 3.0 source-to-pay mvp 推进方案",
  "subtitle": "面向集团高管的阶段性汇报",
  "audience": "集团高管 / cto / 业务负责人",
  "date": "2026-06-27",
  "slides": [
    {
      "title": "以 source-to-pay 闭环作为 mvp 切入点，可同时验证业务价值与架构可行性",
      "bluf": "建议从高频、跨部门、规则清晰的采购闭环入手，在受控范围内验证 erp 3.0 的流程、数据和智能协同能力。",
      "bullets": [
        "业务价值清晰：覆盖需求、寻源、合同、订单、收货、发票与付款等关键节点。",
        "架构验证充分：可检验流程编排、主数据、系统集成和智能辅助能力。",
        "风险可控：以 mvp 方式先行试点，保留关键审批与例外处理的人工控制点。"
      ],
      "visual_type": "process",
      "visual_items": ["需求", "寻源", "合同", "订单", "收货", "发票", "付款", "分析"],
      "speaker_intent": "强调该 mvp 不是局部工具试验，而是目标架构可行性的受控验证。"
    }
  ]
}
```

## Slide fields

| Field | Required | Meaning |
|---|---:|---|
| title | yes | conclusion-first slide title. |
| bluf | recommended | one-sentence management conclusion. |
| bullets | recommended | 3-5 executive bullets. |
| visual_type | optional | process, timeline, architecture, matrix, value_tree, cards, image, or blank. |
| visual_items | optional | labels for generated editable diagram shapes. |
| image_path | optional | image file to place in the lower visual area. |
| speaker_intent | optional | presenter guidance; may be used for notes or internal outline. |

## Visual types

- `process`: horizontal flow with editable boxes and arrows.
- `timeline`: phased roadmap with editable milestones.
- `architecture`: layered architecture or capability map.
- `matrix`: editable table-like layout.
- `value_tree`: benefit tree or value logic.
- `cards`: grouped concept cards.
- `image`: place a supplied image in the lower visual area and keep text above editable.
- `blank`: text-only page using the same executive top area.
