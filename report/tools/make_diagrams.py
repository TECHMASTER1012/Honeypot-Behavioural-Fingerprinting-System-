"""Render the report's diagrams and charts as SVG and screenshot them to PNG.

    python make_diagrams.py <results_dir> <out_dir>
"""
import csv
import json
import statistics
import sys
from collections import defaultdict
from html import escape
from pathlib import Path

from playwright.sync_api import sync_playwright

RES, OUT = Path(sys.argv[1]), Path(sys.argv[2])
OUT.mkdir(parents=True, exist_ok=True)

INK, INK2, LINE, FILL, ACC, ACC_L = "#1f2328", "#4b5563", "#6b7280", "#f3f4f6", "#1c5cab", "#dbe7f6"
FONT = "font-family:'Times New Roman',Times,serif"


# ------------------------------------------------------------------ primitives
def text(x, y, s, size=13, anchor="middle", weight="normal", fill=INK, italic=False):
    st = "font-style:italic;" if italic else ""
    return (f'<text x="{x}" y="{y}" text-anchor="{anchor}" font-size="{size}" font-weight="{weight}" '
            f'fill="{fill}" style="{FONT};{st}">{escape(s)}</text>')


def box(x, y, w, h, lines, fill=FILL, stroke=LINE, rx=6, size=13, bold_first=True, dash=False):
    d = ' stroke-dasharray="5 4"' if dash else ""
    out = [f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rx}" fill="{fill}" stroke="{stroke}" stroke-width="1.3"{d}/>']
    n = len(lines)
    top = y + h / 2 - (n - 1) * (size + 3) / 2 + size / 3
    for i, ln in enumerate(lines):
        out.append(text(x + w / 2, top + i * (size + 3), ln, size if i == 0 else size - 2,
                        weight="bold" if (i == 0 and bold_first) else "normal", fill=INK if i == 0 else INK2))
    return "".join(out)


def arrow(x1, y1, x2, y2, label=None, dash=False, lx=0, ly=-6, size=11, color=LINE, both=False):
    d = ' stroke-dasharray="5 4"' if dash else ""
    ms = ' marker-start="url(#ah)"' if both else ""
    s = f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{color}" stroke-width="1.4" marker-end="url(#ah)"{ms}{d}/>'
    if label:
        s += text((x1 + x2) / 2 + lx, (y1 + y2) / 2 + ly, label, size, fill=INK2, italic=True)
    return s


def poly(points, label=None, lpos=None, dash=False):
    d = ' stroke-dasharray="5 4"' if dash else ""
    pts = " ".join(f"{x},{y}" for x, y in points)
    s = f'<polyline points="{pts}" fill="none" stroke="{LINE}" stroke-width="1.4" marker-end="url(#ah)"{d}/>'
    if label and lpos:
        s += text(lpos[0], lpos[1], label, 11, fill=INK2, italic=True)
    return s


def svg(w, h, body):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">'
            '<defs><marker id="ah" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">'
            f'<path d="M0,0 L10,5 L0,10 z" fill="{LINE}"/></marker></defs>'
            f'<rect width="{w}" height="{h}" fill="white"/>{body}</svg>')


# ------------------------------------------------------------------ diagrams
def architecture():
    b = []
    W = 1000
    layers = [
        ("L6  Enforcement and feedback", "Rule generator (nftables / iptables / Suricata) · rule lifecycle · simulated firewall · allowlist"),
        ("L5  Detection and response", "Live matcher (cosine + containment) · Isolation Forest · episodes · alert manager"),
        ("L4  Fingerprinting", "HDBSCAN clustering · fingerprint store (centroid, MinHash, episodes) · explainable categoriser"),
        ("L3  Behavioural features", "10 s sliding windows · 49 flow-aware features · 10 categorical trait families"),
        ("L2  Replay and capture", "Deterministic replay engine · IP remapping · decoy services · SQLite · WebSocket"),
        ("L1  Data sources and adapters", "CICFlowMeter CSV · Cowrie JSON · OpenCanary JSON · Zeek conn.log → one event schema"),
    ]
    y = 20
    for i, (t, d) in enumerate(layers):
        fill = ACC_L if i in (2, 3) else FILL
        b.append(box(40, y, 700, 62, [t, d], fill=fill, size=15))
        if i < len(layers) - 1:
            b.append(arrow(390, y + 62 + 22, 390, y + 64, None))
        y += 84
    # side columns
    b.append(box(780, 20, 190, 230, ["Web dashboard", "React SOC console", "Replay control", "Live overview", "Fingerprints", "Alerts · Rules", "Evaluation"], fill="white", size=14))
    b.append(box(780, 290, 190, 210, ["Evaluator", "only component that", "reads dataset labels", "confusion matrices", "time to detect / rule", "returning recognition"], fill="white", size=14, dash=True))
    b.append(arrow(780, 135, 742, 135, "REST + WS", ly=-8, both=True))
    b.append(arrow(742, 470, 780, 430, "labels", dash=True, ly=14))
    b.append(text(390, y + 8, "Label-free ObservedEvent records flow upward; ground truth reaches only the evaluator.", 13, fill=INK2, italic=True))
    return svg(W, y + 22, "".join(b))


def dfd0():
    b = []
    b.append(box(40, 70, 170, 70, ["Dataset & honeypot", "log files (CIC, Cowrie,", "OpenCanary, Zeek)"], fill="white", rx=0, size=14))
    b.append(box(40, 230, 170, 60, ["SOC analyst"], fill="white", rx=0, size=15))
    b.append(f'<circle cx="480" cy="180" r="120" fill="{ACC_L}" stroke="{LINE}" stroke-width="1.4"/>')
    b.append(text(480, 172, "0.0 Honeypot behaviour", 16, weight="bold"))
    b.append(text(480, 192, "fingerprinting & adaptive", 16, weight="bold"))
    b.append(text(480, 212, "firewall system", 16, weight="bold"))
    b.append(box(760, 50, 190, 60, ["Firewall rule text", "(nftables, iptables, Suricata)"], fill="white", rx=0, size=14))
    b.append(box(760, 150, 190, 60, ["Dashboard views", "alerts, fingerprints, metrics"], fill="white", rx=0, size=14))
    b.append(box(760, 250, 190, 60, ["Evaluation report", "confusion matrices, timings"], fill="white", rx=0, size=14))
    b.append(arrow(210, 105, 362, 150, "records", ly=-10))
    b.append(arrow(210, 255, 362, 215, "replay plans, approvals, settings", ly=20))
    b.append(arrow(598, 140, 760, 85, "rules", ly=-6))
    b.append(arrow(600, 180, 760, 180, "live state", ly=-8))
    b.append(arrow(598, 220, 760, 275, "metrics", ly=16))
    return svg(990, 360, "".join(b))


def dfd1():
    b = []
    P = lambda x, y, n, t1, t2: box(x, y, 170, 66, [f"{n} {t1}", t2], fill=ACC_L, rx=14, size=14)
    D = lambda x, y, t: (f'<line x1="{x}" y1="{y}" x2="{x + 170}" y2="{y}" stroke="{LINE}" stroke-width="1.4"/>'
                         f'<line x1="{x}" y1="{y + 34}" x2="{x + 170}" y2="{y + 34}" stroke="{LINE}" stroke-width="1.4"/>'
                         + text(x + 85, y + 22, t, 13))
    b.append(box(20, 30, 150, 56, ["Data files", "datasets, honeypot logs"], fill="white", rx=0, size=13))
    b.append(P(220, 25, "1.0", "Ingest", "adapters → Event"))
    b.append(P(440, 25, "2.0", "Replay", "schedule, remap IPs"))
    b.append(P(660, 25, "3.0", "Filter", "simulated firewall"))
    b.append(P(660, 175, "4.0", "Extract", "windowed features"))
    b.append(P(440, 175, "5.0", "Fingerprint", "HDBSCAN, categorise"))
    b.append(P(220, 175, "6.0", "Match & alert", "similarity, episodes"))
    b.append(P(220, 325, "7.0", "Generate rules", "render, lifecycle"))
    b.append(P(660, 325, "8.0", "Evaluate", "labels vs detections"))
    b.append(D(20, 130, "D1 Source catalog"))
    b.append(D(440, 300, "D2 Fingerprint store"))
    b.append(D(440, 380, "D3 Rule store"))
    b.append(D(870, 130, "D4 Event store"))
    b.append(box(20, 410, 150, 50, ["SOC analyst"], fill="white", rx=0, size=14))
    b.append(arrow(170, 58, 220, 58))
    b.append(arrow(390, 58, 440, 58, "events"))
    b.append(arrow(610, 58, 660, 58, "events"))
    b.append(arrow(745, 91, 745, 175, "label-free", lx=34, ly=4))
    b.append(arrow(830, 72, 900, 130, "store", lx=14))
    b.append(arrow(660, 208, 610, 208, "windows", ly=-8))
    b.append(arrow(440, 208, 390, 208, "fps", ly=-8))
    b.append(arrow(525, 241, 525, 300, None))
    b.append(arrow(305, 241, 305, 325, "alerts", lx=26))
    b.append(arrow(390, 360, 440, 390, None))
    b.append(poly([(305, 391), (305, 465), (1065, 465), (1065, 40), (832, 40)], "active rules", (680, 458), dash=True))
    b.append(arrow(955, 164, 790, 325, None, dash=True))
    b.append(text(905, 250, "labels", 11, fill=INK2, italic=True))
    b.append(arrow(95, 130, 255, 91, None))
    b.append(arrow(170, 432, 220, 380, "approve", ly=18))
    return svg(1090, 480, "".join(b))


def usecase():
    b = []

    def actor(x, y, name):
        return (f'<circle cx="{x}" cy="{y}" r="14" fill="white" stroke="{INK}" stroke-width="1.5"/>'
                f'<line x1="{x}" y1="{y + 14}" x2="{x}" y2="{y + 52}" stroke="{INK}" stroke-width="1.5"/>'
                f'<line x1="{x - 22}" y1="{y + 28}" x2="{x + 22}" y2="{y + 28}" stroke="{INK}" stroke-width="1.5"/>'
                f'<line x1="{x}" y1="{y + 52}" x2="{x - 18}" y2="{y + 80}" stroke="{INK}" stroke-width="1.5"/>'
                f'<line x1="{x}" y1="{y + 52}" x2="{x + 18}" y2="{y + 80}" stroke="{INK}" stroke-width="1.5"/>'
                + text(x, y + 102, name, 15, weight="bold"))

    def uc(x, y, t):
        return (f'<ellipse cx="{x}" cy="{y}" rx="132" ry="25" fill="{ACC_L}" stroke="{LINE}" stroke-width="1.3"/>'
                + text(x, y + 5, t, 14))

    b.append(f'<rect x="200" y="15" width="620" height="590" rx="8" fill="none" stroke="{INK}" stroke-width="1.3"/>')
    b.append(text(510, 40, "Honeypot Fingerprinting & Adaptive Firewall", 16, weight="bold"))
    left = [(380, 90, "Select data sources"), (380, 150, "Run replay / demo / mix"), (380, 210, "Control speed, pause, stop"),
            (380, 270, "Monitor live overview"), (380, 330, "Explore & edit fingerprints"), (380, 390, "Triage explained alerts"),
            (380, 450, "Approve / reject / edit rules"), (380, 510, "Export rule text"), (380, 570, "Manage allowlist")]
    right = [(660, 150, "Configure thresholds"), (660, 270, "Switch suggest / auto mode"), (660, 390, "View evaluation metrics"),
             (660, 510, "Reset learned state")]
    for x, y, t in left + right:
        b.append(uc(x, y, t))
    b.append(actor(90, 230, "SOC Analyst"))
    b.append(actor(930, 150, "Administrator"))
    b.append(actor(930, 400, "Researcher"))
    for x, y, _ in left:
        b.append(f'<line x1="115" y1="275" x2="{x - 132}" y2="{y}" stroke="{LINE}" stroke-width="1"/>')
    for (x, y, _), ax, ay in [(right[0], 905, 190), (right[1], 905, 190), (right[3], 905, 190), (right[2], 905, 440)]:
        b.append(f'<line x1="{ax}" y1="{ay}" x2="{x + 132}" y2="{y}" stroke="{LINE}" stroke-width="1"/>')
    b.append(f'<line x1="905" y1="440" x2="512" y2="150" stroke="{LINE}" stroke-width="1" stroke-dasharray="4 4"/>')
    return svg(1020, 620, "".join(b))


def class_diagram():
    b = []

    def cls(x, y, w, name, attrs, meths, accent=False):
        rows = len(attrs) + len(meths)
        h = 30 + 18 * len(attrs) + 18 * len(meths) + 16
        out = [f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="white" stroke="{INK}" stroke-width="1.3"/>',
               f'<rect x="{x}" y="{y}" width="{w}" height="28" fill="{ACC_L if accent else FILL}" stroke="{INK}" stroke-width="1.3"/>',
               text(x + w / 2, y + 19, name, 14, weight="bold")]
        yy = y + 46
        for a in attrs:
            out.append(text(x + 8, yy, a, 12, anchor="start", fill=INK2)); yy += 18
        out.append(f'<line x1="{x}" y1="{yy - 10}" x2="{x + w}" y2="{yy - 10}" stroke="{INK}" stroke-width="1"/>')
        yy += 4
        for m in meths:
            out.append(text(x + 8, yy, m, 12, anchor="start")); yy += 18
        return "".join(out), h

    specs = {
        "Pipeline": (420, 20, 230, ["settings: Settings", "counters: dict"], ["start(plan, speed)", "step(): tick", "run_headless()"], True),
        "ReplayEngine": (40, 20, 230, ["plan: ReplayPlan", "clock: float"], ["step(dt): list[Event]", "pause() / resume()"], False),
        "Adapter": (40, 210, 230, ["name: str"], ["sniff(path): bool", "read(path): Iterator[Event]"], False),
        "Event": (40, 380, 230, ["ts, src_ip, dst_port, proto", "flow, http, auth, content", "ground_truth_label, campaign"], ["observed(): ObservedEvent"], False),
        "SimulatedFirewall": (800, 20, 230, ["rules: list[Rule]", "allowlist: Allowlist"], ["check(ev): accept | drop"], False),
        "FeatureExtractor": (420, 200, 230, ["window=10 s, hop=5 s"], ["extract(events, t): list[WindowVector]"], False),
        "FingerprintEngine": (420, 340, 230, ["scaler: BaselineScaler", "store: FingerprintStore"], ["cluster_pass()", "score(Z, tokens, fps)"], True),
        "Fingerprint": (420, 500, 230, ["id, category, confidence", "centroid, tokens, minhash", "episodes: list"], ["update(windows)"], False),
        "LiveMatcher": (800, 200, 230, ["anomaly: AnomalyModel"], ["process(windows, t): Detection[]"], True),
        "AlertManager": (800, 340, 230, ["alerts: dict"], ["raise_(detection)", "escalate(n)"], False),
        "RuleGenerator": (800, 470, 230, ["mode: suggest | auto"], ["rule_for(fp, episode)", "render_all(rule)"], False),
        "Evaluator": (40, 540, 230, ["records, campaigns"], ["observe(window, truth)", "metrics(): confusion"], False),
    }
    pos = {}
    for n, (x, y, w, a, m, acc) in specs.items():
        s, h = cls(x, y, w, n, a, m, acc)
        b.append(s)
        pos[n] = (x, y, w, h)

    def edge(a, b_, label, side="h", dash=False):
        xa, ya, wa, ha = pos[a]; xb, yb, wb, hb = pos[b_]
        if side == "h":
            if xa < xb:
                return arrow(xa + wa, ya + ha / 2, xb, yb + hb / 2, label, dash)
            return arrow(xa, ya + ha / 2, xb + wb, yb + hb / 2, label, dash)
        if ya < yb:
            return arrow(xa + wa / 2, ya + ha, xb + wb / 2, yb, label, dash, lx=30)
        return arrow(xa + wa / 2, ya, xb + wb / 2, yb + hb, label, dash, lx=30)

    b += [edge("Pipeline", "ReplayEngine", "drives"), edge("Pipeline", "SimulatedFirewall", "uses"),
          edge("ReplayEngine", "Adapter", "reads via", "v"), edge("Adapter", "Event", "creates", "v"),
          edge("Pipeline", "FeatureExtractor", "", "v"), edge("FeatureExtractor", "FingerprintEngine", "", "v"),
          edge("FingerprintEngine", "Fingerprint", "1..*", "v"), edge("FeatureExtractor", "LiveMatcher", "windows"),
          edge("LiveMatcher", "AlertManager", "", "v"), edge("AlertManager", "RuleGenerator", "", "v"),
          edge("FingerprintEngine", "LiveMatcher", "scores"), edge("Event", "Evaluator", "labels", "v", dash=True)]
    b.append(poly([(1030, 520), (1050, 520), (1050, 50), (1032, 50)], "rules", (1060, 290)))
    return svg(1080, 660, "".join(b))


def sequence():
    b = []
    parts = ["Analyst / UI", "Replay engine", "Simulated firewall", "Pipeline", "Live matcher", "Alert manager", "Rule generator"]
    xs = [70 + i * 150 for i in range(len(parts))]
    H = 640
    for x, p in zip(xs, parts):
        b.append(box(x - 62, 15, 124, 40, [p], fill=ACC_L, size=13))
        b.append(f'<line x1="{x}" y1="55" x2="{x}" y2="{H - 15}" stroke="{LINE}" stroke-width="1" stroke-dasharray="5 4"/>')
    msgs = [(0, 1, "start returning replay (10×)"), (1, 2, "part-A events"), (2, 3, "accepted events"),
            (3, 3, "cluster pass → FP-0010"), (3, 6, "rule R-0001 (suggested)"), (0, 6, "switch to auto-apply"),
            (1, 2, "part-B events, new IPs"), (2, 3, "accepted events"), (3, 4, "windows"),
            (4, 4, "S = 0.938 ≥ θ; new episode, disjoint IPs"), (4, 5, "returning-behaviour alert"),
            (5, 6, "rule for (FP-0010, E2)"), (6, 2, "R-0002 active"), (1, 2, "further part-B events"),
            (2, 1, "dropped (58 of 63)", True), (3, 0, "WebSocket tick: alerts, rules, drops", True)]
    y = 90
    for m in msgs:
        a, c, label = m[0], m[1], m[2]
        dash = len(m) > 3
        if a == c:
            x = xs[a]
            b.append(poly([(x, y), (x + 40, y), (x + 40, y + 16), (x + 2, y + 16)], None))
            b.append(text(x + 46, y + 12, label, 12, anchor="start", fill=INK2, italic=True))
            y += 36
            continue
        b.append(arrow(xs[a], y, xs[c] + (-2 if c > a else 2), y, None, dash=dash))
        b.append(text((xs[a] + xs[c]) / 2, y - 6, label, 12, fill=INK2, italic=True))
        y += 34
    return svg(xs[-1] + 90, H, "".join(b))


def gantt():
    tasks = [("Literature survey and problem definition", 1, 3), ("Requirements and dataset study", 2, 4),
             ("Adapters, label table and fixtures", 4, 6), ("Replay engine and returning mode", 5, 7),
             ("Feature extraction and fingerprinting", 6, 9), ("Detection, alerts and rule generation", 8, 10),
             ("Web dashboard (React)", 8, 11), ("Testing and Docker packaging", 10, 12),
             ("Experiments, evaluation and report", 11, 13)]
    b = []
    x0, cw, rh = 330, 52, 34
    for wk in range(1, 14):
        x = x0 + (wk - 1) * cw
        b.append(text(x + cw / 2, 30, f"W{wk}", 13, weight="bold"))
        b.append(f'<line x1="{x}" y1="40" x2="{x}" y2="{45 + rh * len(tasks)}" stroke="#e5e7eb"/>')
    for i, (t, s, e) in enumerate(tasks):
        y = 45 + i * rh
        b.append(text(x0 - 12, y + 22, t, 14, anchor="end"))
        b.append(f'<rect x="{x0 + (s - 1) * cw + 2}" y="{y + 7}" width="{(e - s + 1) * cw - 4}" height="{rh - 14}" rx="4" fill="{ACC}"/>')
    return svg(x0 + 13 * cw + 20, 60 + rh * len(tasks), "".join(b))


# ------------------------------------------------------------------ charts (data-driven)
def axes(x0, y0, w, h, ymax, yticks, xlabels=None, ylabel="", xlabel=""):
    b = []
    for v in yticks:
        y = y0 + h - v / ymax * h
        b.append(f'<line x1="{x0}" y1="{y}" x2="{x0 + w}" y2="{y}" stroke="#e5e7eb"/>')
        b.append(text(x0 - 8, y + 4, f"{v:g}", 12, anchor="end", fill=INK2))
    b.append(f'<line x1="{x0}" y1="{y0 + h}" x2="{x0 + w}" y2="{y0 + h}" stroke="{INK2}"/>')
    if ylabel:
        b.append(f'<text transform="translate({x0 - 46},{y0 + h / 2}) rotate(-90)" text-anchor="middle" font-size="13" fill="{INK}" style="{FONT}">{escape(ylabel)}</text>')
    if xlabel:
        b.append(text(x0 + w / 2, y0 + h + 42, xlabel, 13))
    return "".join(b)


def timeline():
    rows = list(csv.DictReader(open(RES / "demo_timeline_5s.csv")))
    T = [float(r["t"]) for r in rows]
    series = [("unclassified", "Unclassified", "#cfcec7"), ("benign", "Benign", "#8f8e88"),
              ("attack", "SSH brute force", ACC), ("unknown", "Unknown anomaly", "#e34948")]
    x0, y0, w, h, ymax, tmax = 70, 40, 840, 300, 20, 200
    X = lambda t: x0 + t / tmax * w
    Y = lambda v: y0 + h - v / ymax * h
    b = [axes(x0, y0, w, h, ymax, [0, 5, 10, 15, 20], ylabel="Events per second", xlabel="Replay time (s)")]
    for t in range(0, 201, 25):
        b.append(text(X(t), y0 + h + 18, str(t), 12, fill=INK2))
    base = [0.0] * len(rows)
    for key, _, col in series:
        top = [base[i] + float(rows[i][key]) for i in range(len(rows))]
        pts = [f"{X(T[i])},{Y(top[i])}" for i in range(len(rows))] + [f"{X(T[i])},{Y(base[i])}" for i in reversed(range(len(rows)))]
        b.append(f'<polygon points="{" ".join(pts)}" fill="{col}" stroke="white" stroke-width="0.6"/>')
        base = top
    dpts = " ".join(f"{X(T[i])},{Y(float(rows[i]['dropped']))}" for i in range(len(rows)))
    b.append(f'<polyline points="{dpts}" fill="none" stroke="{INK}" stroke-width="2" stroke-dasharray="6 4"/>')
    for t, lab in [(60, "fingerprint + suggested rule"), (110.2, "part B returns"), (115, "returning alert + block")]:
        b.append(f'<line x1="{X(t)}" y1="{y0}" x2="{X(t)}" y2="{y0 + h}" stroke="#0ca30c" stroke-width="1.6" stroke-dasharray="3 3"/>')
    b.append(text(X(60) - 4, y0 - 8, "60 s: fingerprint + suggested rule", 12, anchor="end", fill=INK2))
    b.append(text(X(112), y0 - 8, "110–115 s: part B returns → returning alert + block", 12, anchor="start", fill=INK2))
    lx = x0
    for _, lab, col in series + [("", "Dropped by firewall", None)]:
        if col:
            b.append(f'<rect x="{lx}" y="{y0 + h + 58}" width="14" height="14" fill="{col}"/>')
        else:
            b.append(f'<line x1="{lx}" y1="{y0 + h + 65}" x2="{lx + 20}" y2="{y0 + h + 65}" stroke="{INK}" stroke-width="2" stroke-dasharray="6 4"/>')
        b.append(text(lx + 24, y0 + h + 70, lab, 13, anchor="start"))
        lx += 190
    return svg(940, y0 + h + 90, "".join(b))


def hbars(rows, title_unit, vmin, vmax, ticks, colors, legend, height_per=46, label_w=230, fmt="{:.3f}"):
    """rows: list of (label, [v1, v2, ...])"""
    x0, y0, w = label_w, 40, 620
    n = len(rows)
    k = len(rows[0][1])
    X = lambda v: x0 + (v - vmin) / (vmax - vmin) * w
    b = []
    for t in ticks:
        b.append(f'<line x1="{X(t)}" y1="{y0 - 6}" x2="{X(t)}" y2="{y0 + n * height_per}" stroke="#e5e7eb"/>')
        b.append(text(X(t), y0 + n * height_per + 18, f"{t:g}", 12, fill=INK2))
    bh = (height_per - 12) / k
    for i, (lab, vals) in enumerate(rows):
        y = y0 + i * height_per
        b.append(text(x0 - 10, y + height_per / 2 + 2, lab, 13, anchor="end"))
        for j, v in enumerate(vals):
            yy = y + 4 + j * bh
            b.append(f'<rect x="{X(vmin)}" y="{yy}" width="{max(0, X(v) - X(vmin))}" height="{bh - 2}" rx="2" fill="{colors[j]}"/>')
            b.append(text(X(v) + 5, yy + bh - 4, fmt.format(v), 11, anchor="start", fill=INK2))
    b.append(text(x0 + w / 2, y0 + n * height_per + 40, title_unit, 13))
    lx = x0
    for j, lg in enumerate(legend):
        b.append(f'<rect x="{lx}" y="10" width="14" height="14" fill="{colors[j]}"/>')
        b.append(text(lx + 20, 22, lg, 13, anchor="start"))
        lx += 220
    return svg(x0 + w + 70, y0 + n * height_per + 56, "".join(b))


def ablation():
    r = json.load(open(RES / "results.json"))["e3_ablations"]
    names = {"full": "Full model (θ = 0.85)", "numeric_only": "Numeric only", "categorical_only": "Categorical only",
             "no_anchor": "No anchor", "thr_0.75": "θ = 0.75", "thr_0.80": "θ = 0.80", "thr_0.90": "θ = 0.90",
             "thr_0.95": "θ = 0.95", "dbscan_0.5": "DBSCAN ε = 0.5", "dbscan_1.0": "DBSCAN ε = 1.0", "dbscan_2.0": "DBSCAN ε = 2.0"}
    rows = [(names[a["variant"]] + f"  [{a['returning_recognised']}/7]", [a["binary_f1"], a["macro_f1_online"], a["macro_f1_final"]]) for a in r]
    return hbars(rows, "Score (mixed replay); [n/7] = returning attackers recognised", 0, 1, [0, 0.2, 0.4, 0.6, 0.8, 1.0],
                 [ACC, "#8fb3e0", "#e8a33d"], ["Attack F1", "Macro F1 (online)", "Macro F1 (after clustering)"], height_per=44, label_w=300)


def returning_by_class():
    r = json.load(open(RES / "results.json"))["e2_returning"]
    g = defaultdict(list)
    for x in r:
        g[(x["label"], x["source"])].append(x)
    rows = []
    for (lab, src), xs in g.items():
        sc = [x["score"] for x in xs if x["score"] is not None]
        rec = sum(x["recognised"] for x in xs)
        short = {"PartOfAHorizontalPortScan": "Horizontal scan", "C&C-HeartBeat": "C&C heartbeat"}.get(lab, lab)
        rows.append((f"{short} [{rec}/{len(xs)}]", [statistics.mean(sc) if sc else 0, min(sc) if sc else 0]))
    return hbars(rows, "Similarity of the first returning match; [n/6] = runs recognised", 0.8, 1.0, [0.8, 0.85, 0.9, 0.95, 1.0],
                 [ACC, "#8fb3e0"], ["Mean similarity", "Minimum similarity"], height_per=46, label_w=230)


def hdbscan_scaling():
    r = json.load(open(RES / "results.json"))["e5_throughput"]["hdbscan_scaling"]
    pts = [(int(d["windows"]), float(d["seconds"])) for d in r]
    pts.sort()
    x0, y0, w, h = 80, 30, 560, 260
    xmax = max(p[0] for p in pts) * 1.05
    ymax = 0.45
    X = lambda v: x0 + v / xmax * w
    Y = lambda v: y0 + h - v / ymax * h
    b = [axes(x0, y0, w, h, ymax, [0, 0.1, 0.2, 0.3, 0.4], ylabel="HDBSCAN time (s)", xlabel="Windows in the clustering buffer")]
    for n, _ in pts:
        b.append(text(X(n), y0 + h + 18, f"{n:,}", 12, fill=INK2))
    b.append(f'<polyline points="{" ".join(f"{X(n)},{Y(s)}" for n, s in pts)}" fill="none" stroke="{ACC}" stroke-width="2.2"/>')
    for n, s in pts:
        b.append(f'<circle cx="{X(n)}" cy="{Y(s)}" r="5" fill="{ACC}" stroke="white" stroke-width="2"/>')
        b.append(text(X(n), Y(s) - 10, f"{s:.3f} s", 12, fill=INK2))
    return svg(680, y0 + h + 60, "".join(b))


FIGS = {"fig_arch": architecture, "fig_dfd0": dfd0, "fig_dfd1": dfd1, "fig_usecase": usecase, "fig_class": class_diagram,
        "fig_sequence": sequence, "fig_gantt": gantt, "fig_timeline": timeline, "fig_ablation": ablation,
        "fig_returning": returning_by_class, "fig_hdbscan": hdbscan_scaling}

with sync_playwright() as p:
    br = p.chromium.launch(channel="msedge", headless=True)
    pg = br.new_page(device_scale_factor=2.5)
    for name, fn in FIGS.items():
        pg.set_content(f"<html><body style='margin:0;background:white'>{fn()}</body></html>")
        pg.locator("svg").first.screenshot(path=str(OUT / f"{name}.png"))
        print("wrote", name)
    br.close()
