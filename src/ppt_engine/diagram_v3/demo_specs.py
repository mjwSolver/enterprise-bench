"""
Diagram Engine V3 (Sandbox) - Self-Contained Live Demo Specifications
=====================================================================
Strictly project-neutral enterprise architecture examples showcasing:
  1. Multi-state Scenarios + native PowerPoint Morph (`p159:morph`)
  2. ELK-style orthogonal edge merging (`merge_edges`) + obstacle avoidance
  3. VS Code YAML IntelliSense via `# yaml-language-server: $schema=...`
"""

from __future__ import annotations

MORPH_WALKTHROUGH_YAML = """# yaml-language-server: $schema=./diagram_v3.schema.json
id: event_lakehouse_morph
name: Event-Driven Lakehouse Evolution (Diagram V3 Morph Demo)
theme: metrodata

canvas:
  width: 13.333
  height: 7.5
  unit: in
  background: "#FFFFFF"
  show_grid: true

header:
  show: true
  action_title: "Baseline: Multi-Source Event Ingestion & Lakehouse Platform"
  subtitle: "Single YAML spec compiled into 4 Morph-linked PowerPoint states with merged orthogonal trunks"
  brand_stripes: true

routing:
  algorithm: elk_orthogonal
  merge_edges: true
  avoid_obstacles: true
  edge_edge_spacing: 0.14
  node_clearance: 0.18
  port_spread: true

default_transition:
  type: morph
  morph_option: byObject
  speed: med
  duration_ms: 900

include_base_slide: true
base_label: "Baseline"
step_badge: true
base_notes: |
  Slide 1 (Baseline): Three upstream sources converge through a single ELK-merged orthogonal
  bus into the Event Gateway, then flow through the Stream Processor into Primary Storage
  and the Audit Archive. Press Spacebar to Morph smoothly into Step 2.

containers:
  - id: c_sources
    label: "UPSTREAM SOURCES"
    x: 0.45
    y: 1.40
    w: 2.65
    h: 5.55
    role: neutral
    dashed: true

  - id: c_core
    label: "CLOUD EVENT PLATFORM"
    x: 3.70
    y: 1.40
    w: 5.20
    h: 5.55
    role: boundary
    dashed: true
    tag_badge: "REGION-A"

  - id: c_serving
    label: "STORAGE & SERVING"
    x: 9.50
    y: 1.40
    w: 3.38
    h: 5.55
    role: database
    dashed: true

nodes:
  - id: src_erp
    container_id: c_sources
    title: "Core ERP"
    subtitle: "CDC Batch & Events"
    kicker: "SOURCE"
    x: 0.70
    y: 1.95
    w: 2.15
    h: 1.15
    role: ingress

  - id: src_mobile
    container_id: c_sources
    title: "Mobile Telemetry"
    subtitle: "Clickstream HTTPS"
    kicker: "SOURCE"
    x: 0.70
    y: 3.55
    w: 2.15
    h: 1.15
    role: ingress

  - id: src_partner
    container_id: c_sources
    title: "Partner APIs"
    subtitle: "Webhook Ingestion"
    kicker: "SOURCE"
    x: 0.70
    y: 5.15
    w: 2.15
    h: 1.15
    role: ingress

  - id: api_gw
    container_id: c_core
    title: "Event Gateway"
    subtitle: "Auth, Schema & Routing"
    kicker: "INGRESS"
    x: 4.00
    y: 3.45
    w: 2.05
    h: 1.35
    role: gateway

  - id: stream_proc
    container_id: c_core
    title: "Stream Processor"
    subtitle: "Enrich & Windowing"
    kicker: "COMPUTE"
    x: 6.60
    y: 3.45
    w: 2.05
    h: 1.35
    role: compute

  - id: db_primary
    container_id: c_serving
    title: "Primary Lakehouse"
    subtitle: "Region-A Delta Tables"
    kicker: "ACTIVE"
    shape: cylinder
    x: 9.85
    y: 2.15
    w: 2.70
    h: 1.45
    role: database

  - id: db_audit
    container_id: c_serving
    title: "Audit Archive"
    subtitle: "Immutable Object Store"
    kicker: "COMPLIANCE"
    shape: cylinder
    x: 9.85
    y: 4.70
    w: 2.70
    h: 1.45
    role: neutral

flows:
  - id: f_erp_gw
    source: src_erp
    target: api_gw
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  - id: f_mob_gw
    source: src_mobile
    target: api_gw
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  - id: f_par_gw
    source: src_partner
    target: api_gw
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  - id: f_gw_proc
    source: api_gw
    target: stream_proc
    stroke_hex: "#2563EB"
    stroke_width: 2.5
    label: "Events"
    label_position: above

  - id: f_proc_primary
    source: stream_proc
    target: db_primary
    stroke_hex: "#0284C7"
    stroke_width: 2.5

  - id: f_proc_audit
    source: stream_proc
    target: db_audit
    stroke_hex: "#0284C7"
    stroke_width: 2.5

scenarios:
  - id: scale_out
    label: "Low-Latency Scale-Out"
    dim_others: true
    focus_nodes: [api_gw, stream_proc, db_primary]
    focus_flows: [f_gw_proc, f_proc_primary]
    header:
      action_title: "Phase 2: Add Low-Latency Feature Cache for Real-Time Scoring"
      subtitle: "Notice how Stream Processor glides upward while upstream sources dim to focus executive attention"
    notes: |
      Slide 2 (Scale-Out): PowerPoint Morph glides the Stream Processor upward and smoothly
      fades in the Low-Latency Feature Cache below it, while dimming unrelated upstream sources.
    nodes:
      stream_proc:
        dy: -1.15
        role: active
        highlight: true
        subtitle: "Dual-Sink Streaming"
      api_gw:
        highlight: true
    add_nodes:
      - id: feature_cache
        container_id: c_core
        title: "Feature Cache"
        subtitle: "Sub-10ms Online Store"
        kicker: "NEW TIER"
        x: 6.60
        y: 4.85
        w: 2.05
        h: 1.35
        role: target
    add_flows:
      - id: f_proc_cache
        source: stream_proc
        target: feature_cache
        stroke_hex: "#16A34A"
        stroke_width: 2.8
        label: "Hot Features"
    add_badges:
      - id: b_latency
        x: 6.55
        y: 6.38
        w: 2.15
        h: 0.32
        text: "ONLINE SERVING ENABLED"
        bg_hex: "#DCFCE7"
        text_hex: "#166534"
        border_hex: "#16A34A"

  - id: dr_failover
    label: "DR Failover"
    dim_others: true
    focus_nodes: [stream_proc, db_primary]
    header:
      action_title: "Phase 3: Regional Outage Triggers Automatic Active-Standby Failover"
      subtitle: "Primary Lakehouse degrades in-place while traffic reroutes orthogonally to Standby DR"
    notes: |
      Slide 3 (DR Failover): Primary Lakehouse shifts to red defect styling in-place (zero jump),
      the primary write path switches to dashed red, and a green failover path activates to Region-B DR.
    containers:
      c_serving:
        tag_badge: "FAILOVER ACTIVE"
        tag_bg_hex: "#FEE2E2"
        tag_text_hex: "#991B1B"
    nodes:
      stream_proc:
        dy: -0.90
        role: active
        highlight: true
        subtitle: "Circuit Breaker Open"
      db_primary:
        role: defect
        highlight: true
        kicker: "OUTAGE"
        subtitle: "Region-A Unavailable"
    flows:
      f_proc_primary:
        role: defect
        dashed: true
        label: "Blocked"
    add_nodes:
      - id: db_dr
        container_id: c_serving
        title: "DR Standby Lakehouse"
        subtitle: "Region-B Promoted Primary"
        kicker: "FAILOVER"
        shape: cylinder
        x: 9.85
        y: 3.90
        w: 2.70
        h: 1.45
        role: target
    remove_nodes: [db_audit]
    add_flows:
      - id: f_proc_dr
        source: stream_proc
        target: db_dr
        role: target
        stroke_width: 3.2
        label: "DR Reroute"
    add_badges:
      - id: b_rto
        x: 9.85
        y: 5.65
        w: 2.70
        h: 0.34
        text: "AUTO-FAILOVER  |  ACTIVE"
        bg_hex: "#FEF2F2"
        text_hex: "#991B1B"
        border_hex: "#DC2626"

  - id: target_steady
    label: "Target Steady State"
    header:
      action_title: "Target State: Resilient Active-Active Lakehouse with Online Feature Store"
      subtitle: "All zones restored — merged ingress bus, dual-sink compute, and geo-replicated storage"
    notes: |
      Slide 4 (Target Steady State): Full recovered target architecture. Notice every card glides
      into its clean final grid slot through PowerPoint Morph.
    containers:
      c_core:
        tag_badge: "MULTI-AZ"
        tag_bg_hex: "#DCFCE7"
        tag_text_hex: "#166534"
      c_serving:
        tag_badge: "ACTIVE-ACTIVE"
        tag_bg_hex: "#DCFCE7"
        tag_text_hex: "#166534"
    nodes:
      stream_proc:
        dy: -1.15
        role: target
        subtitle: "Dual-Sink Streaming"
      db_primary:
        role: target
        kicker: "PRIMARY"
        subtitle: "Region-A Healthy"
    add_nodes:
      - id: feature_cache
        container_id: c_core
        title: "Feature Cache"
        subtitle: "Sub-10ms Online Store"
        kicker: "ONLINE"
        x: 6.60
        y: 4.85
        w: 2.05
        h: 1.35
        role: target
      - id: db_dr
        container_id: c_serving
        title: "DR Lakehouse"
        subtitle: "Region-B Live Replica"
        kicker: "REPLICA"
        shape: cylinder
        x: 9.85
        y: 3.85
        w: 2.70
        h: 1.30
        role: target
    remove_nodes: [db_audit]
    add_flows:
      - id: f_proc_cache
        source: stream_proc
        target: feature_cache
        stroke_hex: "#16A34A"
        stroke_width: 2.4
      - id: f_proc_dr
        source: stream_proc
        target: db_dr
        stroke_hex: "#0284C7"
        stroke_width: 2.4
    add_badges:
      - id: b_ready
        x: 9.85
        y: 5.55
        w: 2.70
        h: 0.34
        text: "ACTIVE-ACTIVE  |  RESILIENT"
        bg_hex: "#DCFCE7"
        text_hex: "#166534"
        border_hex: "#16A34A"
"""


ROUTING_SHOWCASE_YAML = """# yaml-language-server: $schema=./diagram_v3.schema.json
id: routing_showcase
name: ELK Orthogonal Edge Merging & Obstacle Bypass Demo
theme: metrodata

canvas:
  width: 13.333
  height: 7.5
  unit: in
  background: "#FFFFFF"
  show_grid: true

header:
  show: true
  action_title: "Edge Routing Showcase: Dense Fan-In, Fan-Out & Obstacle Bypass"
  subtitle: "Comparing V2 standard connectors vs. V3 ELK-style merged orthogonal buses & detour routing"
  brand_stripes: true

routing:
  algorithm: elk_orthogonal
  merge_edges: true
  avoid_obstacles: true
  edge_edge_spacing: 0.14
  node_clearance: 0.20
  port_spread: true

containers:
  - id: c_left
    label: "DATA PRODUCERS"
    x: 0.45
    y: 1.45
    w: 2.45
    h: 5.40
    role: neutral

  - id: c_mid
    label: "GOVERNANCE & ROUTING"
    x: 5.05
    y: 1.45
    w: 3.15
    h: 5.40
    role: boundary

  - id: c_right
    label: "DOWNSTREAM CONSUMERS"
    x: 10.35
    y: 1.45
    w: 2.53
    h: 5.40
    role: database

nodes:
  - id: p_crm
    container_id: c_left
    title: "CRM Feed"
    subtitle: "Customer Events"
    x: 0.68
    y: 1.95
    w: 2.00
    h: 1.10
    role: ingress

  - id: p_billing
    container_id: c_left
    title: "Billing Ledger"
    subtitle: "Invoice Streams"
    x: 0.68
    y: 3.60
    w: 2.00
    h: 1.10
    role: ingress

  - id: p_iot
    container_id: c_left
    title: "Telemetry Feed"
    subtitle: "Edge Metrics"
    x: 0.68
    y: 5.25
    w: 2.00
    h: 1.10
    role: ingress

  - id: m_policy
    container_id: c_mid
    title: "Policy Gatekeeper"
    subtitle: "Sits Directly in Bypass Path"
    kicker: "OBSTACLE"
    x: 5.38
    y: 2.00
    w: 2.48
    h: 1.25
    role: wait

  - id: m_hub
    container_id: c_mid
    title: "Ingestion Bus Hub"
    subtitle: "Fan-In / Fan-Out Router"
    kicker: "CORE"
    x: 5.38
    y: 4.10
    w: 2.48
    h: 1.35
    role: gateway

  - id: t_dw
    container_id: c_right
    title: "Analytics DW"
    subtitle: "BI Reporting"
    shape: cylinder
    x: 10.58
    y: 1.95
    w: 2.08
    h: 1.15
    role: database

  - id: t_ml
    container_id: c_right
    title: "ML Feature Store"
    subtitle: "Model Serving"
    shape: cylinder
    x: 10.58
    y: 3.60
    w: 2.08
    h: 1.15
    role: target

  - id: t_vault
    container_id: c_right
    title: "Compliance Vault"
    subtitle: "Direct Audit Sink"
    shape: cylinder
    x: 10.58
    y: 5.25
    w: 2.08
    h: 1.15
    role: security

flows:
  # 3-way Fan-In into Ingestion Bus Hub (merges into 1 clean trunk!)
  - id: f_crm_hub
    source: p_crm
    target: m_hub
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  - id: f_bill_hub
    source: p_billing
    target: m_hub
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  - id: f_iot_hub
    source: p_iot
    target: m_hub
    stroke_hex: "#2563EB"
    stroke_width: 2.2

  # 3-way Fan-Out from Ingestion Bus Hub (merges into 1 clean trunk!)
  - id: f_hub_dw
    source: m_hub
    target: t_dw
    stroke_hex: "#0284C7"
    stroke_width: 2.2

  - id: f_hub_ml
    source: m_hub
    target: t_ml
    stroke_hex: "#0284C7"
    stroke_width: 2.2

  - id: f_hub_vault
    source: m_hub
    target: t_vault
    stroke_hex: "#0284C7"
    stroke_width: 2.2

  # Long-jump direct audit bypass from CRM Feed -> Analytics DW right across Policy Gatekeeper!
  - id: f_direct_bypass
    source: p_crm
    target: t_dw
    role: defect
    stroke_width: 2.6
    dashed: true
    label: "Direct Bypass (Avoids Obstacle)"
"""
