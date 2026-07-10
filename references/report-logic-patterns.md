# Report Logic Patterns

Use this file when a slide needs a business-report diagram rather than a
generic layout. Pick the pattern first, then map content into slots with
`references/template-slot-schema.md`.

## Selection Rules

- Prefer one logic pattern per slide.
- Use the page title as the claim; the diagram proves or explains it.
- Keep slot text short enough to remain editable and readable.
- If a pattern needs more slots than the content naturally has, choose a simpler
  pattern instead of adding filler.
- If a pattern cannot carry the evidence, split into two slides.

## Pattern Catalog

| Pattern | Best For | Slots | Avoid When |
|---|---|---:|---|
| `pyramid-conclusion` | conclusion-first reasoning, executive summary | 1 conclusion + 3-5 support points | the support points are sequential |
| `issue-tree` | decomposing a broad problem into causes or workstreams | 1 root + 3-6 branches | branches are not mutually distinct |
| `funnel` | filtering leads, risks, customers, projects, or cost items | 3-5 stages | values do not monotonically narrow |
| `fishbone` | root-cause analysis | 1 problem + 4-6 cause groups | causes are actually tasks or timeline events |
| `pdca-cycle` | continuous improvement and operations loops | plan/do/check/act | work is linear and does not repeat |
| `closed-loop` | accountability loops, governance, service response | 4-6 steps | there is no feedback or review step |
| `swot-matrix` | strategy or project assessment | strengths/weaknesses/opportunities/threats | content is mostly actions |
| `two-by-two-matrix` | prioritization and positioning | 2 axes + 4 quadrants | axes are vague or not measurable |
| `before-after` | improvement, transformation, quality uplift | before/after + evidence | there is no comparable baseline |
| `gap-bridge` | target gap and action bridge | current/target/gap/actions | there is no clear target state |
| `roadmap` | staged delivery plans | 3-6 milestones | dates or order are uncertain |
| `timeline` | historical events and progress review | 3-7 events | events are parallel workstreams |
| `process-chain` | operating process or approval flow | 4-7 steps | work branches heavily |
| `raci-grid` | ownership and coordination | roles x tasks | roles are unknown |
| `okr-map` | objective and key results | 1 objective + 3-5 KRs | metrics are missing |
| `kpi-dashboard` | status review and quick management readout | 3-6 metrics | metrics need long explanations |
| `risk-heatmap` | risk prioritization | likelihood x impact + risks | risk ratings are not defined |
| `priority-matrix` | action sequencing | impact x effort + actions | all actions have the same priority |
| `strategy-map` | strategic pillars and initiatives | 3-5 pillars + initiatives | content is tactical only |
| `value-chain` | business or service chain analysis | 4-7 chain links | links are not sequential |
| `stakeholder-map` | communication and influence planning | stakeholder groups + needs | stakeholders are not materially different |
| `ecosystem-map` | platform, partners, channels, community | center + 4-8 surrounding actors | relationships are unknown |
| `architecture-layer` | capability, system, or organization layering | 3-5 layers | layers overlap |
| `comparison-cards` | option comparison | 2-4 options + criteria | too many criteria for a slide |
| `decision-tree` | conditional choices and scenarios | root + branches + outcomes | logic is not deterministic |
| `problem-solution-impact` | proposal narrative | problem/solution/impact | impact cannot be evidenced |
| `three-stage-story` | background, action, result | 3 acts | story needs numeric detail |
| `flywheel` | growth or service compounding effects | 4-6 reinforcing actions | no reinforcing loop exists |
| `waterfall` | financial bridge or contribution analysis | start + deltas + end | deltas do not add up |
| `pareto` | top drivers and concentration | ranked items + cumulative view | no ranked contribution data |

## Business Report Defaults

### Operation Review

Recommended sequence:

1. `kpi-dashboard` for the executive readout.
2. `gap-bridge` for target misses.
3. `fishbone` or `issue-tree` for root causes.
4. `closed-loop` or `pdca-cycle` for next actions.

### Cost Reduction

Recommended sequence:

1. `waterfall` for savings composition.
2. `priority-matrix` for action prioritization.
3. `roadmap` for implementation.
4. `risk-heatmap` for dependency control.

### Quality Improvement

Recommended sequence:

1. `before-after` for visible improvement.
2. `fishbone` for defects or complaints.
3. `pdca-cycle` for improvement mechanism.
4. `kpi-dashboard` for sustainment metrics.

### Project Proposal

Recommended sequence:

1. `problem-solution-impact` for the decision case.
2. `strategy-map` or `architecture-layer` for design.
3. `roadmap` for delivery.
4. `raci-grid` for responsibility.
5. `risk-heatmap` for control.

## Slot Capacity Defaults

| Slot Type | Recommended Length |
|---|---:|
| page title / claim | 18-32 Chinese chars or 8-14 English words |
| diagram node title | 4-10 Chinese chars or 2-5 English words |
| diagram node body | 12-28 Chinese chars or 6-14 English words |
| metric label | 4-8 Chinese chars or 2-4 English words |
| metric explanation | 10-24 Chinese chars or 5-12 English words |
| table cell | 4-16 Chinese chars or 2-8 English words |

When content exceeds the capacity, split the slide or simplify the pattern.

