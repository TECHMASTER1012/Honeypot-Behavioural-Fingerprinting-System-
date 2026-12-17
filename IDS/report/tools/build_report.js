// Builds the BCSE497J Project-I report (VIT template formatting) as a .docx.
// node build_report.js <out.docx>
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, AlignmentType, HeadingLevel,
  PageBreak, Footer, PageNumber, NumberFormat, TableOfContents, WidthType, BorderStyle, ShadingType,
  LevelFormat, TabStopType, TabStopPosition, VerticalAlign, SectionType, HighlightColor,
} = require("docx");

const IMG = path.join(__dirname, "img");
const FONT = "Times New Roman";
const BODY = 24;        // 12 pt
const LINE = 276;       // 1.15 line spacing
const PAGE_W_IN = 5.77; // A4 width minus 1.5 in left and 1 in right margins

// ------------------------------------------------------------------ citations (numbered by first use)
const REFS = {
  aseres2026: 'A. K. Aseres, S. Z. Melese, A. M. Beyene, and L. K. Tegegne, "High-interaction honeypots in cyber deception: Evolution, design, deployment, and future trends," IEEE Access, vol. 14, pp. 99861–99896, 2026, doi: 10.1109/ACCESS.2026.3706613.',
  maraden2026: 'Y. Maraden, Z. Ananda, I. G. D. Nugraha, and R. F. Sari, "DYNAMIT: K-Medoids-based machine learning for scalable honeynet deception and intelligent threat profiling," Electronics, vol. 15, no. 11, Art. no. 2490, 2026, doi: 10.3390/electronics15112490.',
  zhang2023: 'Y.-J. Zhang, W.-J. Liu, K.-N. Guo, and Y.-M. Kang, "Identification of SSH honeypots using machine learning techniques based on multi-fingerprinting," in Proc. IEEE 6th ITNEC, 2023, pp. 1376–1381, doi: 10.1109/ITNEC56291.2023.10082467.',
  aparna2026: 'Aparna S, A. Anilkumar, Mohammed Ashmal P K, and D. S. Kumar, "AI-powered honeypot with intrusion detection system," Int. J. Eng. Develop. Res., vol. 14, no. 2, pp. 744–749, May 2026.',
  moric2025: 'Z. Morić, V. Dakić, and D. Regvart, "Advancing cybersecurity with honeypots and deception strategies," Informatics, vol. 12, no. 1, Art. no. 14, 2025, doi: 10.3390/informatics12010014.',
  oliveira2026: 'R. Oliveira, T. Gomes, D. Pinho, and F. Almeida, "An integrated honeypot and LLM-based framework for near real-time detection and behavioral analysis of malicious activities," J. Cybersecur. Priv., vol. 6, no. 5, Art. no. 147, 2026, doi: 10.3390/jcp6050147.',
  qurbonaliyeva2024: 'D. Qurbonaliyeva and G. Abduraxmanova, "Analysis of methods of attracting attackers in the honeypot," in Proc. 8th Int. Conf. Future Netw. Distrib. Syst. (ICFNDS \'24), 2024, pp. 897–904, doi: 10.1145/3726122.3726253.',
  balogh2025: 'Á. Balogh, E. Kail, M. Érsők, and A. Bánáti, "Possibilities for optimization of real time attacker profiling with honeypots," in Proc. IEEE 19th SACI, 2025, pp. 111–116, doi: 10.1109/SACI66288.2025.11030113.',
  pashaei2022: 'A. Pashaei, M. E. Akbari, M. Zolfy Lighvan, and A. Charmin, "Early intrusion detection system using honeypot for industrial control networks," Results Eng., vol. 16, Art. no. 100576, 2022, doi: 10.1016/j.rineng.2022.100576.',
  savage2025: 'E. Savage, N. D. Bastian, and R. Zhou, "Attack behavior observations and profiling through varying cyber deception mechanisms," in Proc. IEEE Military Commun. Conf. (MILCOM), 2025, pp. 758–763, doi: 10.1109/MILCOM64451.2025.11310496.',
  beltran2026: 'P. Beltrán-López, M. Gil Pérez, and P. Nespoli, "Enhancing strategic decision-making via semantic inference: An adaptive framework for threat actor profiling," Inf. Fusion, vol. 134, Art. no. 104359, 2026, doi: 10.1016/j.inffus.2026.104359.',
  lim2026: 'T. K. Lim and B. Hobert, "Enhancing honeypot-based cyber attribution using hierarchical clustering," Digital Threats: Research and Practice, ACM, 2026.',
  mallik2026: 'S. V. Mallikarjunaradhya, R. Pavithra, N. Sanjay, J. C. Sriram, and S. V. S. Yadav, "Adaptive real-time intrusion prevention framework using Double DQN and prioritized experience replay," in Proc. ICAUC, IEEE, 2026.',
  silaen2025: 'M. Silaen, J. S. Suroso, and C. Lim, "Capturing post-login behaviors in MS SQL honeypots," 2025.',
  shahzad2026: 'F. Shahzad, M. Saleh, and R. N. B. Ujjan, "An autonomous AI-driven cyber deception framework with behaviour-based attribution," Computers, 2026.',
  slimani2026: 'S. Slimani et al., "SAFIRE: An intelligent adaptive security framework for IoT environments using edge honeypots, AI-IDS and SDN," J. Netw. Comput. Appl., 2025/2026.',
  mahija2025: 'S. G. Mahija, "The evolution of honeypots: From rudimentary traps to AI-driven intelligent deception systems," IEEE, 2025.',
  zhangshi2023: 'Y. Zhang and Y. Shi, "Constructing dynamic honeypot using machine learning," in Proc. 8th Int. Conf. Cyber Secur. Inf. Eng., 2023, pp. 116–120.',
  bartwal2022: 'U. Bartwal, S. Mukhopadhyay, R. Negi, and S. Shukla, "Security orchestration, automation, and response engine for deployment of behavioural honeypots," in Proc. IEEE DSC, 2022, pp. 1–8.',
  lanka2024: 'P. Lanka, K. Gupta, and C. Varol, "Intelligent threat detection—AI-driven analysis of honeypot data to counter cyber threats," Electronics, vol. 13, no. 13, Art. no. 2465, 2024.',
  wang2024: 'Z. Wang et al., "HoneyGPT: Breaking the trilemma in terminal honeypots with large language model," arXiv:2406.01882, 2024.',
  sladic2024: 'M. Sladić, V. Valeros, C. Catania, and S. Garcia, "LLM in the shell: Generative honeypots," in Proc. IEEE EuroS&PW, 2024, pp. 430–435.',
  guan2023: 'C. Guan, H. Liu, G. Cao, S. Zhu, and T. La Porta, "HoneyIoT: Adaptive high-interaction honeypot for IoT devices through reinforcement learning," in Proc. 16th ACM WiSec, 2023, pp. 49–59.',
  gazdar2025: 'T. Gazdar, L. Murad, S. Al-Jahdali, F. Zwawi, and R. Mandili, "TangleNet: An advanced cyber deception model based on reinforcement learning," Rev. Rom. Inform. Autom., vol. 35, pp. 23–36, 2025.',
  guan2024: 'C. Guan, G. Cao, and S. Zhu, "HoneyLLM: Enabling shell honeypots with large language models," in Proc. IEEE CNS, 2024, pp. 1–9.',
  otal2024: 'H. T. Otal and M. A. Canbaz, "LLM honeypot: Leveraging large language models as advanced interactive honeypot systems," in Proc. IEEE CNS, 2024.',
  ilg2025: 'N. Ilg, D. Germek, P. Duplys, and M. Menth, "Beekeeper: Accelerating honeypot analysis with LLM-driven feedback," IEEE Access, vol. 13, pp. 168034–168054, 2025.',
  javadpour2024: 'A. Javadpour, F. Ja\'fari, T. Taleb, M. Shojafar, and C. Benzaïd, "A comprehensive survey on cyber deception techniques to improve honeypot performance," Comput. Secur., vol. 140, Art. no. 103792, 2024.',
  lanz2025: 'S. Lanz et al., "Optimizing Internet of Things honeypots with machine learning: A review," Appl. Sci., vol. 15, Art. no. 5251, 2025.',
  anwar2022: 'A. H. Anwar, C. A. Kamhoua, N. O. Leslie, and C. Kiekintveld, "Honeypot allocation for cyber deception under uncertainty," IEEE Trans. Netw. Service Manage., vol. 19, pp. 3438–3452, 2022.',
};
const order = [];
function c(...keys) {
  const nums = keys.map((k) => {
    if (!REFS[k]) throw new Error("unknown ref " + k);
    if (!order.includes(k)) order.push(k);
    return order.indexOf(k) + 1;
  });
  return "[" + nums.join("], [") + "]";
}

// ------------------------------------------------------------------ text helpers
// inline markup: **bold**, *italic*, ^sup^, ~sub~, {{placeholder}} (yellow highlight)
function runs(s, base = {}) {
  const out = [];
  const re = /(\*\*(?:[^*]|\*(?!\*))+\*\*|\*[^*]+\*|\^[^^]+\^|~[^~]+~|\{\{[^}]+\}\})/g;
  let last = 0, m;
  while ((m = re.exec(s))) {
    if (m.index > last) out.push(new TextRun({ text: s.slice(last, m.index), font: FONT, ...base }));
    const t = m[0];
    if (t.startsWith("**")) out.push(...runs(t.slice(2, -2), { ...base, bold: true }));
    else if (t.startsWith("{{")) out.push(new TextRun({ text: t.slice(2, -2), highlight: "yellow", font: FONT, ...base }));
    else if (t.startsWith("*")) out.push(new TextRun({ text: t.slice(1, -1), italics: true, font: FONT, ...base }));
    else if (t.startsWith("^")) out.push(new TextRun({ text: t.slice(1, -1), superScript: true, font: FONT, ...base }));
    else out.push(new TextRun({ text: t.slice(1, -1), subScript: true, font: FONT, ...base }));
    last = m.index + t.length;
  }
  if (last < s.length) out.push(new TextRun({ text: s.slice(last), font: FONT, ...base }));
  return out;
}
const P = (s, o = {}) => new Paragraph({
  children: runs(s, o.run || {}), alignment: o.align ?? AlignmentType.JUSTIFIED,
  spacing: { line: o.line ?? LINE, after: o.after ?? 120, before: o.before ?? 0 }, indent: o.indent, keepNext: o.keepNext,
});
const blank = (n = 1) => Array.from({ length: n }, () => new Paragraph({ children: [new TextRun({ text: "", font: FONT })] }));
const pageBreak = () => new Paragraph({ children: [new PageBreak()] });
const bullets = (items, ref = "bul") => items.map((t) => new Paragraph({
  children: runs(t), numbering: { reference: ref, level: 0 }, alignment: AlignmentType.JUSTIFIED,
  spacing: { line: LINE, after: 60 },
}));
let numList = 0;
const numbered = (items) => { numList += 1; return items.map((t) => new Paragraph({
  children: runs(t), numbering: { reference: "num", level: 0, instance: numList }, alignment: AlignmentType.JUSTIFIED,
  spacing: { line: LINE, after: 60 } })); };

let chapter = 0, figN = 0, tabN = 0, eqN = 0, algN = 0;
function chapterHead(title) {
  chapter += 1; figN = 0; tabN = 0; eqN = 0; algN = 0;
  return [
    new Paragraph({ children: [new TextRun({ text: `CHAPTER ${chapter}`, bold: true, size: 32, font: FONT })],
      alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { after: 120, line: 360 } }),
    new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: `${chapter}. ${title.toUpperCase()}`, font: FONT })],
      alignment: AlignmentType.CENTER, spacing: { after: 240, line: 360 } }),
  ];
}
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT })],
  spacing: { before: 240, after: 120, line: LINE }, keepNext: true });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun({ text: t, font: FONT })],
  spacing: { before: 180, after: 100, line: LINE }, keepNext: true });

function pngSize(file) {
  const b = fs.readFileSync(file);
  if (b[0] === 0x89) return [b.readUInt32BE(16), b.readUInt32BE(20)];
  return [253, 70];
}
function figure(file, caption, widthIn = PAGE_W_IN) {
  figN += 1;
  const f = path.join(IMG, file);
  const [w, h] = pngSize(f);
  const wpx = Math.round(widthIn * 96), hpx = Math.round(wpx * h / w);
  return [
    new Paragraph({ alignment: AlignmentType.CENTER, keepNext: true, spacing: { before: 120, after: 60 },
      children: [new ImageRun({ type: "png", data: fs.readFileSync(f), transformation: { width: wpx, height: hpx },
        altText: { title: caption, description: caption, name: file } })] }),
    new Paragraph({ style: "FigCaption", children: [new TextRun({ text: `Figure ${chapter}.${figN}: ${caption}`, font: FONT })] }),
  ];
}
const B = { style: BorderStyle.SINGLE, size: 4, color: "808080" };
function table(caption, headers, rows, widthsIn, opts = {}) {
  tabN += 1;
  const total = widthsIn.reduce((a, b) => a + b, 0);
  const tw = Math.round(total * 1440);
  const cw = widthsIn.map((w) => Math.round(w * 1440));
  const size = opts.size ?? 20;
  const cell = (t, i, head) => new TableCell({
    width: { size: cw[i], type: WidthType.DXA }, borders: { top: B, bottom: B, left: B, right: B },
    shading: head ? { fill: "D9E2F3", type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 50, bottom: 50, left: 90, right: 90 }, verticalAlign: VerticalAlign.CENTER,
    children: String(t).split("\n").map((ln) => new Paragraph({
      alignment: head ? AlignmentType.CENTER : (opts.align?.[i] ?? AlignmentType.LEFT), spacing: { line: 240, after: 0 },
      children: runs(ln, { size, bold: head || undefined }) })),
  });
  return [
    new Paragraph({ style: "TabCaption", keepNext: true, children: [new TextRun({ text: `Table ${chapter}.${tabN}: ${caption}`, font: FONT })] }),
    new Table({ width: { size: tw, type: WidthType.DXA }, columnWidths: cw, alignment: AlignmentType.CENTER,
      rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
        ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((t, i) => cell(t, i, false)) }))] }),
    new Paragraph({ children: [], spacing: { after: 120 } }),
  ];
}
function eq(text) {
  eqN += 1;
  return new Paragraph({
    tabStops: [{ type: TabStopType.CENTER, position: 4150 }, { type: TabStopType.RIGHT, position: 8300 }],
    spacing: { before: 80, after: 120, line: LINE },
    children: [new TextRun({ text: "\t", font: FONT }), ...runs(text, { italics: false }), new TextRun({ text: `\t(${chapter}.${eqN})`, font: FONT })],
  });
}
function code(lines, title) {
  const out = [];
  if (title) out.push(new Paragraph({ keepNext: true, spacing: { before: 120, after: 60 }, children: [new TextRun({ text: title, bold: true, font: FONT, size: 22 })] }));
  lines.split("\n").forEach((ln, i, arr) => out.push(new Paragraph({
    shading: { fill: "F3F4F6", type: ShadingType.CLEAR, color: "auto" }, keepLines: true,
    spacing: { line: 240, after: 0, before: 0 }, keepNext: i < arr.length - 1 && arr.length < 40,
    children: [new TextRun({ text: ln.length ? ln : " ", font: "Courier New", size: 17 })] })));
  out.push(new Paragraph({ children: [], spacing: { after: 120 } }));
  return out;
}
function algorithm(title, steps) {
  algN += 1;
  return [
    new Paragraph({ keepNext: true, spacing: { before: 120, after: 60 }, border: { top: B, bottom: B },
      children: runs(`**Algorithm ${chapter}.${algN}:** ${title}`, { size: 22 }) }),
    ...steps.map((s, i) => new Paragraph({ keepNext: i < steps.length - 1, spacing: { line: 252, after: 0 },
      indent: { left: 360 + (s.match(/^ */)[0].length * 120), hanging: 360 },
      children: runs(`${i + 1}:  ${s.trim()}`, { size: 22 }) })),
    new Paragraph({ border: { top: B }, spacing: { after: 120 }, children: [] }),
  ];
}

// ------------------------------------------------------------------ front matter
const TITLE = "Behavioural Fingerprinting of Honeypot and Flow Telemetry for Returning-Attacker Recognition and Adaptive Firewall Rule Generation";
const STUDENTS = [["{{Reg. No. 1}}", "SAKSHAM MISHRA"], ["{{Reg. No. 2}}", "SAHIL MOHRIL"], ["{{Reg. No. 3}}", "RAMYASH GUPTA"]];
const C = AlignmentType.CENTER;
const ctr = (s, o = {}) => new Paragraph({ alignment: C, spacing: { line: o.line ?? 360, after: o.after ?? 120, before: o.before ?? 0 },
  children: runs(s, { size: o.size ?? 28, bold: o.bold, italics: o.italic }) });

const titlePage = [
  ctr("B.Tech. BCSE497J - Project-I", { size: 32, bold: true, after: 360, before: 400 }),
  ctr(TITLE.toUpperCase(), { size: 36, bold: true, after: 480 }),
  ctr("Submitted in partial fulfillment of the requirements for the degree of", { size: 24, italic: true, after: 200 }),
  ctr("Bachelor of Technology", { size: 32, bold: true, after: 60 }),
  ctr("in", { size: 28, italic: true, after: 60 }),
  ctr("Computer Science and Engineering", { size: 32, bold: true, after: 240 }),
  ctr("by", { size: 24, italic: true, after: 200 }),
  ...STUDENTS.map(([r, n]) => new Paragraph({ alignment: C, spacing: { line: 360, after: 60 },
    children: [...runs(r, { size: 28, bold: true }), new TextRun({ text: "     " + n, bold: true, size: 28, font: FONT })] })),
  ctr("Under the Supervision of", { size: 28, bold: true, before: 360, after: 60 }),
  ctr("**{{<Project Guide Name>}}**", { size: 28, after: 60 }),
  ctr("{{<Designation>}}", { size: 28, after: 60 }),
  ctr("School of Computer Science and Engineering (SCOPE)", { size: 28, after: 360 }),
  new Paragraph({ alignment: C, spacing: { after: 240 }, children: [new ImageRun({ type: "jpg", data: fs.readFileSync(path.join(IMG, "vit_logo.jpeg")),
    transformation: { width: 300, height: 83 }, altText: { title: "VIT logo", description: "Vellore Institute of Technology logo", name: "vit_logo" } })] }),
  ctr("October 2026", { size: 24 }),
];

const heading = (t) => new Paragraph({ alignment: C, spacing: { after: 360, line: 360 },
  children: [new TextRun({ text: t, bold: true, underline: {}, size: 28, font: FONT })] });
const unheading = (t, size = 32) => new Paragraph({ alignment: C, spacing: { after: 360, line: 360 },
  children: [new TextRun({ text: t, bold: true, size, font: FONT })] });
const indented = (s) => P(s, { line: 360, indent: { firstLine: 720 } });

const declaration = [
  heading("DECLARATION"),
  indented(`I hereby declare that the project entitled **${TITLE}** submitted by me, for the award of the degree of *Bachelor of Technology in Computer Science and Engineering* to VIT is a record of bonafide work carried out by me under the supervision of Prof. / Dr. {{<< Guide Name >>}}.`),
  indented("I further declare that the work reported in this project has not been submitted and will not be submitted, either in part or in full, for the award of any other degree or diploma in this institute or any other institute or university."),
  ...blank(5),
  P("Place : Vellore", { align: AlignmentType.LEFT, line: 360, after: 0 }),
  P("Date  :", { align: AlignmentType.LEFT, line: 360 }),
  new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { before: 240 }, children: [new TextRun({ text: "Signature of the Candidate", bold: true, font: FONT, size: BODY })] }),
];

const certificate = [
  heading("CERTIFICATE"),
  indented(`This is to certify that the project entitled **${TITLE}** submitted by **Saksham Mishra ({{Reg. No. 1}}), Sahil Mohril ({{Reg. No. 2}}) and Ramyash Gupta ({{Reg. No. 3}})**, **School of Computer Science and Engineering**, VIT, for the award of the degree of *Bachelor of Technology in Computer Science and Engineering*, is a record of bonafide work carried out by them under my supervision during Fall Semester 2026-2027, as per the VIT code of academic and research ethics.`),
  indented("The contents of this report have not been submitted and will not be submitted either in part or in full, for the award of any other degree or diploma in this institute or any other institute or university. The project fulfills the requirements and regulations of the University and in my opinion meets the necessary standards for submission."),
  ...blank(3),
  P("Place : Vellore", { align: AlignmentType.LEFT, line: 360, after: 0 }),
  P("Date  :", { align: AlignmentType.LEFT, line: 360 }),
  new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { before: 240, after: 960 }, children: [new TextRun({ text: "Signature of the Guide", bold: true, font: FONT, size: BODY })] }),
  new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 960 }, children: [new TextRun({ text: "Examiner(s)", bold: true, font: FONT, size: BODY })] }),
  ctr("**{{<< Head of the Department >>}}**", { size: 24, after: 0 }),
  ctr("**Computer Science and Engineering**", { size: 24 }),
];

const ack = [
  heading("ACKNOWLEDGEMENTS"),
  P("We are deeply grateful to the management of Vellore Institute of Technology (VIT) for providing us with the opportunity and resources to undertake this project. Their commitment to fostering a conducive learning environment has been instrumental in our academic journey, and the infrastructure provided by VIT enabled us to explore and develop our ideas to their fullest potential.", { line: 360 }),
  P("Our sincere thanks to Dr. Jaisankar N, the Dean of the School of Computer Science and Engineering (SCOPE), for his unwavering support and encouragement. His leadership and dedication to academic excellence and innovation have been a constant source of motivation, and we appreciate his efforts in creating an environment that nurtures creativity and critical thinking.", { line: 360 }),
  P("We express our profound appreciation to {{<Head of Department's Name>}}, the Head of the {{<Department Name>}}, for the insightful guidance and continuous support. The expertise, constructive feedback and encouragement we received were crucial in shaping the direction of this project and in overcoming the challenges we faced.", { line: 360 }),
  P("We are immensely thankful to our project guide, {{<Guide's Name>}}, for the dedicated mentorship and invaluable feedback. The patience, knowledge and thoughtful guidance we received were pivotal in refining our ideas and methodology, and have enriched our overall academic experience.", { line: 360 }),
  P("Thank you all for your contributions and support.", { line: 360 }),
  ...blank(2),
  new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Saksham Mishra", bold: true, font: FONT, size: BODY })] }),
  new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Sahil Mohril", bold: true, font: FONT, size: BODY })] }),
  new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Ramyash Gupta", bold: true, font: FONT, size: BODY })] }),
];

const tocPages = [
  unheading("TABLE OF CONTENTS"),
  new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" }),
  pageBreak(),
  unheading("List of Figures"),
  new TableOfContents("List of Figures", { hyperlink: true, stylesWithLevels: [{ styleName: "FigCaption", level: 1 }] }),
  pageBreak(),
  unheading("List of Tables"),
  new TableOfContents("List of Tables", { hyperlink: true, stylesWithLevels: [{ styleName: "TabCaption", level: 1 }] }),
];

const ABBR = [
  ["API", "Application Programming Interface"], ["ASN", "Autonomous System Number"], ["ATT&CK", "Adversarial Tactics, Techniques and Common Knowledge"],
  ["C2 / C&C", "Command and Control"], ["CIC", "Canadian Institute for Cybersecurity"], ["CNN", "Convolutional Neural Network"],
  ["CSV", "Comma-Separated Values"], ["DBSCAN", "Density-Based Spatial Clustering of Applications with Noise"], ["DDoS", "Distributed Denial of Service"],
  ["DFD", "Data Flow Diagram"], ["DMZ", "Demilitarised Zone"], ["DQN", "Deep Q-Network"], ["FN", "False Negative"], ["FP", "False Positive / Fingerprint (by context)"],
  ["FTP", "File Transfer Protocol"], ["HDBSCAN", "Hierarchical Density-Based Spatial Clustering of Applications with Noise"],
  ["HTTP", "Hypertext Transfer Protocol"], ["ICS", "Industrial Control System"], ["IDS", "Intrusion Detection System"], ["IoC", "Indicator of Compromise"],
  ["IoT", "Internet of Things"], ["IP", "Internet Protocol"], ["IPS", "Intrusion Prevention System"], ["JSON", "JavaScript Object Notation"],
  ["LLM", "Large Language Model"], ["LSTM", "Long Short-Term Memory"], ["ML", "Machine Learning"], ["MTTD", "Mean Time to Detect"],
  ["P95", "95th Percentile"], ["PCA", "Principal Component Analysis"], ["REST", "Representational State Transfer"], ["RL", "Reinforcement Learning"],
  ["SARSA", "State–Action–Reward–State–Action"], ["SDN", "Software-Defined Networking"], ["SIEM", "Security Information and Event Management"],
  ["SOC", "Security Operations Centre"], ["SQL", "Structured Query Language"], ["SSH", "Secure Shell"], ["SYN", "TCP Synchronise flag"],
  ["TCP", "Transmission Control Protocol"], ["TN", "True Negative"], ["TP", "True Positive"], ["TSV", "Tab-Separated Values"],
  ["TTD", "Time to Detect"], ["TTR", "Time to Rule"], ["t-SNE", "t-distributed Stochastic Neighbour Embedding"], ["UDP", "User Datagram Protocol"],
  ["UI", "User Interface"], ["WS", "WebSocket"],
];
const SYM = [
  ["W", "Sliding-window length (10 s)"], ["H", "Hop between windows (5 s)"], ["n~min~", "Minimum events for a per-IP entity (3)"],
  ["z~j~", "Scaled value of feature j"], ["μ~j~^base^", "Baseline mean of feature j"], ["σ~j~^buf^", "Buffer standard deviation of feature j"],
  ["η", "Anchor constant of the cosine similarity (2)"], ["cos*(w, F)", "Anchored cosine similarity of window w and fingerprint F"],
  ["J^⊂^(w, F)", "Per-family Jaccard containment"], ["S(w, F)", "Combined similarity score"], ["w~n~, w~c~", "Numeric and categorical weights (0.6, 0.4)"],
  ["θ", "Similarity threshold for a match (0.85)"], ["γ", "Categoriser confidence"], ["ε~k~, I~k~", "k-th episode of a fingerprint and its source-IP set"],
  ["g~e~", "Episode gap (25 s)"], ["φ", "Split fraction of the returning-attacker plan"], ["ρ~s~(a)", "Seeded IP remapping of address a"],
  ["c", "Time-compression factor of a replay selection"], ["Δ", "Fixed replay step (0.25 s)"], ["λ", "Token-bucket rate of a rate-limit rule"],
  ["P, R, F1", "Precision, recall and F1 score"], ["C~ij~", "Confusion-matrix count: true behaviour i, detected category j"],
];
const twoCol = (rows, w1 = 1.6, w2 = 4.1) => new Table({
  width: { size: Math.round((w1 + w2) * 1440), type: WidthType.DXA }, columnWidths: [w1 * 1440, w2 * 1440].map(Math.round),
  borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE },
    insideHorizontal: { style: BorderStyle.NONE }, insideVertical: { style: BorderStyle.NONE } },
  rows: rows.map(([a, b]) => new TableRow({ children: [a, b].map((t, i) => new TableCell({
    width: { size: Math.round((i ? w2 : w1) * 1440), type: WidthType.DXA },
    borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
    children: [new Paragraph({ spacing: { line: 276, after: 40 }, children: runs(t, { size: BODY }) })] })) })),
});
const abbrPage = [unheading("List of Abbreviations"), twoCol(ABBR)];
const symPage = [unheading("Symbols and Notations"), twoCol(SYM)];

const ABSTRACT = [
  "Honeypots attract attackers because they have no legitimate users, so every connection they record is suspect. Most deployments, however, stop at collecting logs: analysts read them by hand, blocking decisions are taken on individual IP addresses, and an attacker who simply rotates to new addresses is treated as a stranger every time. This project builds and evaluates an end-to-end system that turns honeypot and network-flow telemetry into behavioural fingerprints, recognises the same behaviour when it returns from new addresses, and converts each recognition into firewall rules.",
  "The system ingests four real log formats through dedicated adapters: CICFlowMeter CSV files of the CIC-IDS2017 and CIC-DDoS2019 datasets, Cowrie and OpenCanary honeypot JSON logs, and Zeek conn.log files, including IoT-23 labelled captures. All are mapped onto one event schema. Dataset labels are kept only for evaluation; the detection pipeline receives a label-free view of every event. A deterministic replay engine streams selected slices of these files at 1×, 10× or 100× speed, can mix sources, and offers a returning-attacker mode that splits an attack class in time and replays its second half from consistently remapped IP addresses. No packet is ever sent on a network: all attack traffic consists of replayed records.",
  "Every five seconds, the system computes 49 flow-aware behavioural features and ten families of categorical traits for each source and for groups of sparse sources. HDBSCAN discovers behaviour clusters without labels and stores them as fingerprints with a centroid, a MinHash trait signature, an explainable rule-based category and a list of episodes. Live windows are matched with a weighted combination of anchored cosine similarity and per-family Jaccard containment, an Isolation Forest proposes candidates for unknown behaviour, and a new episode whose sources are disjoint from all earlier ones raises a returning-behaviour alert. Matches generate nftables, iptables and Suricata rules that pass through a suggested, approved, active and expired lifecycle and are enforced only in an in-application simulated firewall with an allowlist that is never blocked. A React web console lets an analyst run replays, inspect fingerprints and explained alerts, approve rules and view confusion matrices.",
  "The system was evaluated on format-faithful sample files of each source, looped by the replay engine. Measured in the running web application, the scripted demonstration recognised the returning SSH brute-force attacker within one five-second window from a new address, at a similarity of 0.938, and the automatically applied rule blocked 58 of its 63 returning events. A mixed replay of eight slices reached an attack-versus-benign precision of 1.000 and an F1 of 0.886, with a per-behaviour macro F1 of 0.995 after clustering. In a headless sweep, returning attackers were recognised in 40 of 42 runs. The pipeline processed 9,187 events per second and the simulated firewall 108,849 events per second, and no allowlisted event was ever dropped. The main limitation found is that the rule-based categoriser named only 3 of 7 returning classes correctly, because time compression distorts absolute rate thresholds.",
];
const abstractPage = [
  new Paragraph({ alignment: C, spacing: { after: 240, line: 360 }, children: [new TextRun({ text: "ABSTRACT", bold: true, size: 32, font: FONT })] }),
  ...ABSTRACT.map((s) => P(s)),
];

// ------------------------------------------------------------------ chapters
const ch = [];
const add = (...xs) => xs.flat().forEach((x) => ch.push(x));

// Chapter 1
add(chapterHead("Introduction"));
add(H2("1.1 Background"));
add(P(`An intrusion detection system (IDS) watches traffic for signs of attack, either by matching known signatures or by flagging behaviour that differs from a learned normal profile. Both approaches have well-known weaknesses: signatures cannot see attacks that have not yet been catalogued, and anomaly detectors produce large numbers of false alarms because malicious traffic is rare compared with legitimate traffic. A honeypot approaches the problem from the other side. It is a decoy system with no production role and no legitimate users, so any interaction with it is suspicious by definition ${c("moric2025", "qurbonaliyeva2024")}.`));
add(P(`Honeypot research has moved from single emulated hosts to hybrid honeynets, decoys cloned from real hosts, adaptive shells driven by reinforcement learning and interactive responses generated by large language models ${c("aseres2026", "mahija2025", "maraden2026", "sladic2024", "wang2024", "gazdar2025")}. Machine learning is now routinely applied to the data that honeypots collect ${c("lanz2025", "lanka2024", "oliveira2026")}. The research question has shifted with it: early work asked what an attacker did; current work asks who the attacker is, how capable they are, and how the defence should respond automatically.`));
add(P(`A **behavioural fingerprint** is a compact description of *how* a source behaves during an observation window: how often it connects, how its packets are shaped and timed, which services, ports, paths, user names and commands it uses. Studies of SSH honeypots show that such descriptors separate automated bots from human operators far more reliably than payload signatures, and that they remain stable when an attacker changes infrastructure ${c("savage2025", "lim2026", "balogh2025")}. This project uses behavioural fingerprints as the unit of detection and of response.`));
add(H2("1.2 Motivations"));
add(P("Four practical problems motivate this work:"));
add(bullets([
  "**Address rotation defeats IP block lists.** Botnets and scanning campaigns move between addresses within minutes. A defence that remembers only addresses treats the same campaign as a new stranger each time it returns.",
  "**Honeypot logs are read by hand.** Logs from different decoys are large, mixed and stored in incompatible formats, which delays any useful intelligence and makes correlation across sensors difficult.",
  "**Profiling rarely leads to action.** Systems that profile attackers usually stop at reports, while systems that block traffic usually act on flow signatures, not on behavioural clusters. Few designs close the loop from telemetry to enforcement.",
  `**Evaluation is weak and hard to reproduce.** Results are often reported on very small samples, with labels derived from the system's own rules, or only on public benchmarks that contain no deception traffic ${c("oliveira2026", "aparna2026")}.`,
]));
add(P("A reproducible system that fingerprints behaviour, recognises it when it returns, explains every decision and proposes reversible firewall rules addresses all four problems at once, and can be evaluated against independent ground truth."));
add(H2("1.3 Scope of the Project"));
add(P("The project delivers a working prototype together with its evaluation. The following are **in scope**:"));
add(bullets([
  "Input adapters for CICFlowMeter CSV (CIC-IDS2017, CIC-DDoS2019), Cowrie JSON, OpenCanary JSON and Zeek conn.log (TSV and JSON, including IoT-23 labelled files).",
  "A single, auditable table that maps dataset labels to behaviour names, with behaviours that no supported dataset provides marked as *no data source*.",
  "A deterministic replay engine with speed control, source and label selection, time slicing, mixing and a returning-attacker mode.",
  "Flow-aware feature extraction, HDBSCAN-based fingerprinting, similarity matching, anomaly candidates, episodes and explained alerts.",
  "Generation of firewall rules as text for nftables, iptables and Suricata, a rule lifecycle, an allowlist and an in-application simulated firewall.",
  "A web console for a security operations centre (SOC) and an evaluation module with confusion matrices and timing metrics.",
  "Packaging with Docker Compose and a non-Docker path, automated tests and reproducible experiment scripts.",
]));
add(P("The following are **out of scope** by design: capturing live traffic, sending packets of any kind to any host (including localhost), executing firewall commands on the host, and malware or payload analysis. Behaviours for which no labelled dataset is supported — search-engine crawlers, aggressive scrapers, ICMP floods and stealthy scans — are not simulated."));

// Chapter 2
add(chapterHead("Project Description and Goals"));
add(H2("2.1 Literature Review"));
add(P("The literature relevant to this project falls into four groups: the design of honeypots and deception platforms, behavioural profiling and attribution of attackers, learning-based and language-model-based analysis of honeypot data, and automated response. All studies reviewed here were published in 2022 or later."));
add(H3("2.1.1 Honeypot and Deception Platforms"));
add(P(`Aseres et al. review fifteen years of high-interaction honeypots, propose the HONEYLIFECYCLE framework for design, deployment and evaluation, and describe a seven-layer Adaptive High-Interaction Honeypot that combines LSTM analytics, generative emulation and reinforcement-learning adaptation ${c("aseres2026")}. Recent surveys trace the field from rudimentary traps to AI-driven deception systems ${c("mahija2025", "javadpour2024")}, and Lanz et al. review machine learning for IoT honeypots, reporting random-forest accuracy of up to 0.96 but also high computational cost and little real-world testing ${c("lanz2025")}. Morić et al. compare seven open-source honeypots (Dionaea, Cowrie, Honeyd, Kippo, Amun, Glastopf and Thug) on nine criteria in a segmented testbed ${c("moric2025")}, and Qurbonaliyeva and Abduraxmanova analyse how decoys attract and hold attackers, recommending the demilitarised zone as the default placement ${c("qurbonaliyeva2024")}.`));
add(P(`Dynamic honeynets configure themselves to the surrounding network. Zhang and Shi build Honeyd profiles from K-Means centroids of scanned hosts ${c("zhangshi2023")}, Bartwal et al. deploy behavioural honeypots through a security orchestration engine ${c("bartwal2022")}, and DYNAMIT clones real hosts selected by K-Medoids over a hybrid Manhattan–Jaccard distance. Under an aggressive Nmap scan, DYNAMIT's decoys returned the same service sets as their templates, while an unmodified T-Pot exposed more than 100 conflicting services ${c("maraden2026")}. Anwar et al. allocate honeypots on an attack graph under uncertainty ${c("anwar2022")}, and Silaen et al. capture post-login behaviour in MS SQL honeypots ${c("silaen2025")}. Generative decoys replace scripted responses with language models: shelLM, HoneyGPT, HoneyLLM and the LLM honeypot of Otal and Canbaz all produce shell output with an LLM ${c("sladic2024", "wang2024", "guan2024", "otal2024")}, while HoneyIoT and TangleNet adapt their responses with reinforcement learning ${c("guan2023", "gazdar2025")}. Zhang et al. demonstrate the opposite risk: their multi-fingerprinting model identified 589 Kippo and Cowrie honeypots among 30,000 SSH hosts listed by Shodan ${c("zhang2023")}.`));
add(H3("2.1.2 Behavioural Profiling and Attribution"));
add(P(`Savage et al. ran high-interaction, low-interaction and no-deception SSH hosts side by side and clustered per-IP profiles with K-Means; only total sessions and active days separated the data, giving three classes: one-off probes, returning brute-forcers and persistent campaigns ${c("savage2025")}. Lim and Hobert reduce about 112,000 SSH sessions to 176 behavioural patterns and 18 Ward clusters, 7 of which survive validation against indicators of compromise ${c("lim2026")}. Balogh et al. score attack patterns out of 420 and separate human Capture-The-Flag participants (122 points on average) from Internet bots (41 points) ${c("balogh2025")}. Beltrán-López et al. aggregate CICFlowMeter flows per attacker into 90 features and infer 24 ontology attributes such as skill, attitude and automation level, with F1-macro between 0.63 and 0.999 ${c("beltran2026")}. Lanka et al. apply AI-driven analysis to honeypot data ${c("lanka2024")}, and Shahzad et al. describe an autonomous deception framework with behaviour-based attribution ${c("shahzad2026")}.`));
add(H3("2.1.3 Learning-Based and LLM-Based Analysis"));
add(P(`Aparna et al. pair an HTTP/SSH honeypot with a CNN–LSTM detector trained on CIC-IDS2017 and report about 95.6% accuracy, a benchmark score rather than a measurement on honeypot data ${c("aparna2026")}. Pashaei et al. train an early intrusion detection system for industrial honeypots with adversarial SARSA and report an accuracy of about 0.99 ${c("pashaei2022")}. The most carefully evaluated LLM pipeline, by Oliveira et al., reached 94.23% accuracy on 52 observations of a Cowrie honeypot; however, its ablation showed that the deterministic rules alone matched that figure, while the LLM alone fell to 55.77% ${c("oliveira2026")}. Beekeeper uses LLM feedback to accelerate honeypot analysis ${c("ilg2025")}.`));
add(H3("2.1.4 Automated Response"));
add(P(`The Double-DQN intrusion prevention system of Mallikarjunaradhya et al. chooses to allow, block or throttle each flow and reports 1.8 ms inference per flow ${c("mallik2026")}. SAFIRE feeds edge honeypots into an AI-based IDS whose decisions are carried out by software-defined networking ${c("slimani2026")}. Table 2.1 summarises the most relevant studies.`));
add(table("Summary of reviewed literature", ["Study", "Approach", "Data / evaluation", "Key result", "Limitation"], [
  [`DYNAMIT ${c("maraden2026")}`, "K-Medoids host cloning; Docker decoys", "Synthetic 40–1,000-host networks", "Decoys indistinguishable under Nmap -sV", "Five services; fails on micro-segmented networks"],
  [`Zhang et al. ${c("zhang2023")}`, "RF pre-screen + five-element model", "Intranet; 30,000 Shodan IPs", "589 honeypots found; AUC 0.93", "Attacker-side; static fingerprints"],
  [`Savage et al. ${c("savage2025")}`, "Per-IP profiles; K-Means (k = 3)", "3 live SSH hosts", "Probes, returners, persistent campaigns", "Only two usable features"],
  [`Lim & Hobert ${c("lim2026")}`, "ATT&CK one-hot; Ward clustering", "~112,000 SSH sessions", "18 clusters, 7 IoC-robust", "Quadratic cost; SSH only"],
  [`Balogh et al. ${c("balogh2025")}`, "Additive attack-pattern scoring", "CTF + 4 days on the Internet", "122 vs 41 points (human vs bot)", "Rewards volume, not intent"],
  [`Beltrán-López et al. ${c("beltran2026")}`, "Ontology; expert system; RF/GBC + SHAP", "Public APT/IoT/ICS flows", "F1-macro 0.63–0.999", "No deception traffic"],
  [`Oliveira et al. ${c("oliveira2026")}`, "Rules + local LLM (Mistral-Nemo 12B)", "52 lab observations", "94.23% accuracy; rules alone equal", "Small sample; LLM adds no accuracy"],
  [`Aparna et al. ${c("aparna2026")}`, "CNN–LSTM IDS with honeypot", "CIC-IDS2017", "~95.6% accuracy", "Benchmark only"],
  [`Pashaei et al. ${c("pashaei2022")}`, "Adversarial SARSA IDS for ICS", "ICS MITM/DDoS; S7 PLCs", "Accuracy ~0.99", "One testbed"],
  [`Mallikarjunaradhya et al. ${c("mallik2026")}`, "Double-DQN allow/block/throttle", "UNSW-NB15", "1.8 ms per flow", "No behavioural clusters"],
  [`SAFIRE ${c("slimani2026")}`, "Edge honeypots + AI-IDS + SDN", "IoT environments", "Automated SDN response", "Signature/flow-level input"],
], [1.15, 1.25, 1.15, 1.15, 1.07], { size: 18 }));
add(H2("2.2 Research Gap"));
add(P("The review reveals a division of labour. Deception-focused work makes decoys convincing but leaves analysis to people; profiling work characterises behaviour but rarely acts on it; response work acts quickly, but on flow- or signature-level inputs rather than behavioural clusters. In particular:"));
add(bullets([
  "No evaluated system explicitly measures **re-identification of a behaviour after its source addresses change**, although several studies argue that behavioural descriptors survive infrastructure rotation.",
  "Clustering in the profiling literature uses K-Means or Ward linkage, which assume similar cluster densities; network behaviours differ in density by orders of magnitude (a flood produces hundreds of near-identical windows, a scan only a handful).",
  "Few systems keep dataset labels strictly away from the detector, so reported accuracy often partly measures agreement with the system's own rule vocabulary.",
  "Generated firewall rules are rarely staged, explained, rendered for several platforms and protected by an allowlist.",
  "Most evaluations rely on one format of telemetry; heterogeneous honeypot logs and flow datasets are rarely combined in one feature space with explicit handling of fields a source cannot observe.",
]));
add(H2("2.3 Objectives"));
add(numbered([
  "To design label-isolated input adapters for four real telemetry formats and a single label-to-behaviour mapping table.",
  "To build a deterministic replay engine with a returning-attacker mode that replays part of an attack from consistently remapped IP addresses.",
  "To extract flow-aware behavioural features that treat unobservable fields as missing rather than zero.",
  "To discover behaviour clusters without labels using HDBSCAN and store them as explainable fingerprints.",
  "To recognise returning behaviour through similarity matching and episode tracking, and to raise explained alerts.",
  "To generate firewall rules in three formats with a staged lifecycle, an allowlist invariant and simulated enforcement.",
  "To provide a web console for analysts and an evaluator that reports confusion matrices and timing metrics against independent labels.",
  "To evaluate the system with ablations and performance measurements, and to report clearly what was not measured.",
]));
add(H2("2.4 Problem Statement"));
add(P("Given recorded honeypot logs and labelled network-flow datasets, design and implement a system that (i) learns behavioural fingerprints of attack activity without using labels, (ii) recognises the same behaviour when it reappears from previously unseen IP addresses, (iii) explains each detection in terms of measurable features and traits, and (iv) converts recognitions into staged, reversible and allowlist-safe firewall rules — while never sending network traffic or executing commands on the host, and while keeping ground truth separate from detection so that the evaluation is independent."));
add(H2("2.5 Project Plan"));
add(P("The project was carried out over thirteen weeks in the phases shown in Figure 2.1 and Table 2.2. Development was incremental: each phase ended with automated tests before the next began."));
add(figure("fig_gantt.png", "Project plan (Gantt chart)", 5.77));
add(table("Project phases and deliverables", ["Phase", "Weeks", "Deliverables"], [
  ["Literature survey and problem definition", "1–3", "Survey of 2022+ honeypot and profiling studies; problem statement"],
  ["Requirements and dataset study", "2–4", "Functional and non-functional requirements; dataset formats; label table"],
  ["Adapters and fixtures", "4–6", "Four adapters; 20–50-record fixtures per format; adapter tests"],
  ["Replay engine", "5–7", "Deterministic engine; returning-attacker and demo plans"],
  ["Features and fingerprinting", "6–9", "49 features; HDBSCAN; MinHash; categoriser; similarity"],
  ["Detection, alerts and rules", "8–10", "Matcher; episodes; alert manager; rule generator; simulated firewall"],
  ["Web dashboard", "8–11", "React SOC console with seven views"],
  ["Testing and packaging", "10–12", "61 backend tests; frontend tests; Docker Compose"],
  ["Experiments and report", "11–13", "Experiment harness; web capture; paper and report"],
], [2.2, 0.7, 2.87]));

// Chapter 3
add(chapterHead("Technical Specification"));
add(H2("3.1 Requirements"));
add(H3("3.1.1 Functional Requirements"));
add(table("Functional requirements", ["ID", "Requirement"], [
  ["FR1", "Detect and parse CICFlowMeter CSV, Cowrie JSON, OpenCanary JSON and Zeek conn.log (TSV/JSON) files placed in the data folder."],
  ["FR2", "Map dataset labels to behaviour names through one configuration table; mark behaviours with no data source."],
  ["FR3", "Pass only label-free events to every detection component; give labels only to the evaluator."],
  ["FR4", "Replay selected sources, labels and time slices at 1×, 10× or 100×, with pause, resume, stop and mixing."],
  ["FR5", "Provide a returning-attacker mode (time split, IP remapping, timestamps shifted to the present) and a deterministic demo."],
  ["FR6", "Extract per-window behavioural features with explicit handling of missing fields."],
  ["FR7", "Discover fingerprints by unsupervised clustering and categorise them with an explanation."],
  ["FR8", "Match live windows to fingerprints, flag anomalies and raise deduplicated, escalating alerts, including returning-behaviour alerts."],
  ["FR9", "Generate firewall rules as nftables, iptables and Suricata text with a suggested → approved → active → expired/rejected lifecycle."],
  ["FR10", "Enforce active rules only in a simulated firewall; never block allowlisted sources."],
  ["FR11", "Provide a web console for replay control, live monitoring, fingerprints, alerts, rules, evaluation and settings."],
  ["FR12", "Report precision, recall, F1, confusion matrices, time to detect and time to rule against dataset labels."],
], [0.6, 5.17]));
add(H3("3.1.2 Non-Functional Requirements"));
add(table("Non-functional requirements", ["Category", "Requirement"], [
  ["Safety", "No raw sockets, no packets sent to any host, no firewall command executed on the host; rules are text only."],
  ["Reproducibility", "Replay results identical for a given plan regardless of wall-clock speed or step size."],
  ["Performance", "Process at least 1,000 events/s end to end on a laptop; dashboard updates at least four times per second."],
  ["Explainability", "Every match, alert and rule carries a human-readable reason and its score breakdown."],
  ["Portability", "One-command start with Docker Compose; a non-Docker path for Windows and Linux."],
  ["Cost", "No paid APIs or external services; offline mock GeoIP."],
  ["Maintainability", "Modular backend packages; automated tests for every module."],
  ["Usability", "Dark and light themes; colour never the only carrier of meaning; virtualised tables for large event lists."],
], [1.4, 4.37]));
add(H2("3.2 Feasibility Study"));
add(H3("3.2.1 Technical Feasibility"));
add(P("All components rely on mature open-source libraries. scikit-learn 1.5 provides HDBSCAN and Isolation Forest; pandas parses CSV files of several gigabytes in chunks; FastAPI and WebSocket support streaming state to the browser; React with Recharts renders live charts. The public datasets (CIC-IDS2017, CIC-DDoS2019, IoT-23) and the honeypot log formats are documented and freely available. Replaying recorded telemetry instead of capturing live traffic removes the need for network privileges, isolated testbeds or special hardware, and makes every experiment reproducible. Measurements in Chapter 7 confirm that a mid-range laptop processes more than 9,000 events per second."));
add(H3("3.2.2 Economic Feasibility"));
add(P("The project has no direct monetary cost. Every library, tool and dataset used is free and open source, no cloud service or paid API is required, and development and evaluation ran on an existing student laptop. Running the system in production would require only a small virtual machine or container host; enforcement on a real network would reuse existing nftables, iptables or Suricata installations, for which the system already emits rule text."));
add(H3("3.2.3 Social Feasibility"));
add(P("The system supports security analysts by reducing manual log reading and by explaining every decision, which increases trust and allows an analyst to overrule it. Rules are staged and reversible, unknown-anomaly rules are never applied automatically, and the allowlist protects critical services, which limits the risk of the defence harming legitimate users. Because the system works on recorded logs and never sends traffic, it raises none of the legal concerns associated with active deception or with probing third-party hosts; source addresses in published results can be redacted."));
add(H2("3.3 System Specification"));
add(H3("3.3.1 Hardware Specification"));
add(table("Hardware specification", ["Component", "Used for development and evaluation", "Minimum recommended"], [
  ["Processor", "Intel Core i5-1235U (10 cores, 12 threads)", "Dual-core x86-64 or ARM64"],
  ["Memory", "15.7 GB RAM", "4 GB RAM (8 GB with full datasets)"],
  ["Storage", "SSD", "2 GB free plus dataset size (CIC-IDS2017 ≈ 1.1 GB of CSV)"],
  ["Display", "1920 × 1080", "1366 × 768"],
  ["Network", "Not required (no traffic is sent)", "Not required"],
], [1.2, 2.5, 2.07]));
add(H3("3.3.2 Software Specification"));
add(table("Software specification", ["Layer", "Software", "Version"], [
  ["Operating system", "Windows 11 (also Linux/macOS via Docker)", "—"],
  ["Backend language", "Python", "3.11"],
  ["Web framework", "FastAPI, Uvicorn", "0.115.6, 0.32.1"],
  ["Persistence", "SQLModel over SQLite (WAL mode)", "0.0.22"],
  ["Data and ML", "pandas, NumPy, scikit-learn, joblib", "2.2.3, 2.1.3, 1.5.2, 1.4.2"],
  ["Testing (backend)", "pytest, httpx", "8.3.4, 0.28.1"],
  ["Frontend", "React, React Router, TypeScript", "18.3.1, 6.28.0, 5.6.3"],
  ["Build and styling", "Vite, Tailwind CSS", "5.4.11, 3.4.15"],
  ["Charts and tables", "Recharts, @tanstack/react-virtual", "2.13.3, 3.10.9"],
  ["Testing (frontend)", "Vitest; production-build smoke test", "2.1.5"],
  ["Packaging", "Docker, Docker Compose, nginx", "—"],
  ["Datasets", "CIC-IDS2017, CIC-DDoS2019, IoT-23; Cowrie, OpenCanary, Zeek logs", "—"],
], [1.5, 2.9, 1.37]));

// Chapter 4
add(chapterHead("Design Approach and Details"));
add(H2("4.1 System Architecture"));
add(P("The system is organised in six layers (Figure 4.1). Files in the data folder are indexed by a catalog that records each file's adapter, labels, record counts and time range (L1). The replay engine streams selected slices through decoy services that fill in protocol responses; a simulated firewall drops events that match active rules, and the capture layer persists events to SQLite and streams batched updates to the dashboard over WebSocket (L2). Accepted events cross into the detection pipeline as label-free *ObservedEvent* records. Feature extraction (L3), fingerprinting (L4), matching and alerting (L5) and rule generation (L6) run in one synchronous, deterministic orchestrator. A background thread drives the orchestrator in real time, while tests and experiment scripts call it directly. Only the evaluator receives the full events with their labels."));
add(figure("fig_arch.png", "Layered system architecture", 5.77));
add(P("**Label isolation.** The Event record holds timestamps, endpoints, flow totals (duration, packets, bytes, TCP flag counts), HTTP fields, authentication fields, command and payload content, and the dataset label and campaign identifier. The detection pipeline receives a different type, ObservedEvent, which has no label or campaign field at all, so no detection component can read a label even by mistake; a unit test enforces this. Table 4.1 shows an excerpt of the label table, which maps normalised dataset labels to 19 behaviour keys."));
add(table("Dataset-label to behaviour mapping (excerpt)", ["Dataset labels", "Behaviour"], [
  ["DoS Hulk, DoS GoldenEye, DDoS (2017), WebDDoS", "HTTP flood"],
  ["DoS slowloris, DoS Slowhttptest", "Slowloris"],
  ["PortScan; PartOfAHorizontalPortScan (IoT-23)", "Port scan (fast)"],
  ["SSH-Patator / FTP-Patator", "SSH / FTP brute force"],
  ["Web Attack – Brute Force", "Web login brute force"],
  ["Web Attack – XSS, Sql Injection", "Web vulnerability probing"],
  ["Syn (CIC-DDoS2019)", "SYN flood"],
  ["DrDoS_*, UDP, UDP-lag, TFTP, LDAP, …", "UDP flood / amplification"],
  ["Bot; C&C*, Okiru (IoT-23)", "Botnet / C2"],
  ["Infiltration, Heartbleed", "Infiltration"],
  ["No data source", "Crawler, scraper, ICMP flood, stealthy scan, credential stuffing, post-login shell"],
], [3.4, 2.37]));
add(H2("4.2 Design"));
add(H3("4.2.1 Data Flow Diagram"));
add(P("The context diagram (Figure 4.2) shows the system as one process. It receives data files and analyst input, and produces rule text, dashboard views and evaluation reports. The level-1 diagram (Figure 4.3) decomposes it into eight processes and four data stores. Ground-truth labels flow only from the event store to the evaluation process (dashed), and active rules flow back from rule generation to the simulated firewall."));
add(figure("fig_dfd0.png", "Data flow diagram – level 0 (context diagram)", 5.77));
add(figure("fig_dfd1.png", "Data flow diagram – level 1", 5.77));
add(H3("4.2.2 Use Case Diagram"));
add(P("Three actors interact with the system (Figure 4.4). The **SOC analyst** selects sources, runs replays, monitors activity, explores and edits fingerprints, triages alerts, approves or rejects rules, exports rule text and maintains the allowlist. The **administrator** configures thresholds, switches between suggest and auto-apply modes and resets learned state. The **researcher** runs replays and views evaluation metrics."));
add(figure("fig_usecase.png", "Use case diagram", 5.6));
add(H3("4.2.3 Class Diagram"));
add(P("Figure 4.5 shows the main classes of the backend. *Pipeline* orchestrates one replay step: it pulls events from *ReplayEngine*, which reads them through an *Adapter*, filters them through *SimulatedFirewall*, and passes the accepted events to *FeatureExtractor*. *FingerprintEngine* owns the scaler and the *Fingerprint* store and runs the periodic clustering pass; *LiveMatcher* scores each window against active fingerprints and the *AnomalyModel*; *AlertManager* deduplicates and escalates alerts; and *RuleGenerator* creates and renders rules, which return to the firewall. *Evaluator* is the only class that consumes labels."));
add(figure("fig_class.png", "Class diagram of the backend", 5.77));
add(H3("4.2.4 Sequence Diagram"));
add(P("Figure 4.6 traces the returning-attacker scenario. Part A of an attack class streams from its original address; a clustering pass creates fingerprint FP-0010 and a suggested rule. After the operator switches to auto-apply, part B streams from a remapped address. The live matcher scores its window at 0.938 against FP-0010, opens a new episode whose source set is disjoint from earlier episodes, and the alert manager raises a returning-behaviour alert. The episode rule is activated and the simulated firewall drops 58 of the 63 returning events, while the dashboard receives every change through WebSocket ticks."));
add(figure("fig_sequence.png", "Sequence diagram of returning-attacker recognition", 5.77));

// Chapter 5
add(chapterHead("Methodology and Testing"));
add(H2("5.1 Module Description"));
add(H3("5.1.1 Input Adapters"));
add(P("Each adapter detects its format by sniffing the first lines of a file and yields Event records. **CICFlowMeter CSV:** each row, a bidirectional flow, becomes one flow event. Headers are matched after stripping whitespace, against both the 2017 and the newer CICFlowMeter spellings; *Infinity* and *NaN* become missing values. CIC-IDS2017 writes afternoon times on a 12-hour clock without AM/PM, so hours 1–7 are shifted by 12 hours, and minute-resolution timestamps are spread evenly within the minute in file order. **Cowrie:** connect, login success and failure, command, download and session-close events are mapped, and the source port of each session's connect event is carried to its later events. **OpenCanary:** port-scan log types 5001–5005 become probe events with TCP flags taken from the kernel log, and SSH, FTP, HTTP, MySQL and other login types become authentication attempts. **Zeek conn.log:** TSV files with a *#fields* header and JSON-lines files are accepted; flag counts are derived from the connection *history* string, and IoT-23 *conn.log.labeled* files, whose last columns are joined by spaces, are split correctly, with *detailed-label* becoming the dataset label."));
add(H3("5.1.2 Deterministic Replay Engine"));
add(P("A *selection* names a source, optional label and time filters, an offset o on the replay timeline, a compression factor c (dataset seconds per replay second), a row cap, a sampling stride, an optional label override and a loop count. A dataset event at time t~d~ in a slice starting at t~0~ is scheduled at replay time"));
add(eq("r = o + (t~d~ − t~0~) / c,      t = b + r"));
add(P("where b is the wall-clock time at which the replay started, so timestamps are shifted to the present. All selections are merged in a heap keyed by r, and the engine advances in fixed steps of Δ = 0.25 s regardless of the requested speed (Algorithm 5.1). A plan therefore always produces the same event sequence, which a unit test checks with step sizes of 0.1, 1 and 5 s. When processing falls behind, the replay clock slows down instead of skipping events."));
add(algorithm("Deterministic replay step", [
  "Input: heap Q of (r, k, e); replay clock r~c~; base time b; script Σ",
  "r~1~ ← r~c~ + Δ;  E ← ∅",
  "while Q ≠ ∅ and min(Q).r < r~1~ do",
  "  (r, k, e) ← Pop(Q);  e.t ← b + r;  E ← E ∪ {e}",
  "fire every unfired script step s ∈ Σ with s.r < r~1~   (narrate, switch mode, force clustering)",
  "r~c~ ← r~1~;  return E",
]));
add(P("**Returning-attacker mode** (Algorithm 5.2) takes the records of one attack class in time order and splits them at fraction φ. Part A replays with its original addresses after a benign baseline. Part B replays after a gap longer than the episode gap, with every source address a replaced by ρ~s~(a), a deterministic remapping derived from a keyed BLAKE2b hash with seed s, so all records from one original source share one new address. Both parts use the same compression factor, so their rates remain comparable. Short slices can be looped; benign background loops receive fresh addresses on each copy so that a handful of hosts does not turn into periodic beacons."));
add(algorithm("Returning-attacker plan", [
  "Input: records R of class ℓ sorted by time; split φ; part-A length T~A~; gap g; baseline T~0~; seed s",
  "n~A~ ← ⌊φ|R|⌋;  A ← R~1..nA~;  B ← R~nA+1..|R|~",
  "m~A~ ← ⌈60/|A|⌉;  m~B~ ← ⌈60/|B|⌉   (loop counts)",
  "c ← span(A, m~A~) / T~A~   (shared compression)",
  "o~A~ ← T~0~;  o~B~ ← o~A~ + span(A, m~A~)/c + g",
  "add benign background spanning the plan, looped with fresh IPs if short",
  "add (A, o~A~, c, m~A~) with campaign κ~A~",
  "add (B, o~B~, c, m~B~, remap = ρ~s~) with campaign κ~B~ and parent κ~A~",
  "script: force a clustering pass at the end of A",
]));
add(H3("5.1.3 Flow-Aware Feature Extraction"));
add(P("Every hop H = 5 s, events in the trailing window W = 10 s are grouped into *entities*. A source IP becomes an entity when it has at least n~min~ = 3 events in the window or at least 12 events in a 300 s history. Otherwise its events join a *campaign-cluster group* keyed by traffic shape (protocol, service, well-known port and a request class such as SYN-only, RST, established, authentication, HTTP page, sensitive path or command). This is how spoofed SYN floods and distributed credential attacks, which produce only one or two events per source, become visible. For each entity the extractor computes the 49 features summarised in Table 5.1; count and rate features are transformed by log(1 + x). Two examples are"));
add(eq("half_open = |T~ho~| / |T|"));
add(eq("reply = log(1 + mean~e∈F~ b~e~ / max(1, f~e~))"));
add(P("where T are TCP events with flag information, T~ho~ those with SYN but no ACK and no reply packets, and f~e~, b~e~ the forward and backward packets of flows F that report both. Inter-arrival statistics include the coefficient of variation CV = σ/μ and burstiness B = (σ − μ)/(σ + μ)."));
add(P("**Missing values.** A feature that a source cannot observe is NaN, not zero: flag ratios are undefined for Cowrie logins, and HTTP ratios are undefined for CIC flows. After scaling, NaN becomes 0, the baseline value, so it contributes nothing to similarity, and the categoriser skips it. Treating “not observed” as “zero” would make every Cowrie window look like a perfect non-SYN-flood. Each entity also carries token sets in ten **categorical trait families**: service and event type, top ports and a port-spread bucket, flag shapes, log~2~ size buckets, paths, user agents, user names, passwords, command verbs and command bigrams, and payload tokens."));
add(table("Numeric feature families (49 features)", ["Family", "Features"], [
  ["Volume", "events/s, packets/s, bytes/s, connections/s (log)"],
  ["Protocol", "TCP/UDP/ICMP ratio, SYN ratio, SYN:ACK, RST ratio, half-open ratio"],
  ["Flow shape", "duration, packets per flow, bytes per flow, reply ratio"],
  ["Packets", "size mean, size standard deviation, size entropy"],
  ["Timing", "inter-arrival mean and standard deviation, CV, burstiness"],
  ["Breadth", "unique destination ports, destination IPs, paths, users, passwords; source-port diversity"],
  ["Authentication", "auth ratio, fail rate, fail ratio, success after failure, user diversity"],
  ["HTTP", "HTTP ratio, error ratio, user-agent diversity, path entropy, sensitive-path ratio"],
  ["Content", "command count, command ratio"],
  ["Service", "web, SSH/Telnet, FTP and DNS ratios"],
  ["Sources", "long-horizon ports, events and destination IPs; number of sources; rate per source"],
], [1.4, 4.37]));
add(H3("5.1.4 Fingerprinting"));
add(P("**Scaling.** A standard scaler fitted on the recent window buffer supplies the spread, floored at 0.2 so that near-constant features cannot dominate; the centre is the mean of a benign baseline period (the first 30 s of a replay), so normal traffic lies near the origin:"));
add(eq("z~j~ = clip((x~j~ − μ~j~^base^) / max(σ~j~^buf^, 0.2), −8, 8),   z~j~ ← 0 if x~j~ is NaN"));
add(P("**Clustering.** Behaviour densities differ by orders of magnitude, so DBSCAN's single radius either merges sparse groups or splits dense ones. HDBSCAN keeps the most stable clusters across densities, needs no number of clusters and labels leftovers as noise. Every 15 s the clustering pass (Algorithm 5.3) runs on unassigned windows only; it first re-matches leftovers against existing fingerprints so that stragglers of a known behaviour do not seed a mixed cluster."));
add(algorithm("Clustering pass and fingerprint placement", [
  "Input: window buffer B; fingerprint store S; threshold θ",
  "re-categorise fingerprints whose centroid has drifted",
  "U ← {w ∈ B : w has no fingerprint};  refit the spread on B",
  "for each w ∈ U: (F, s) ← best active fingerprint;  if s ≥ θ then Update(F, {w})",
  "L ← HDBSCAN(z(U′), min_cluster_size = 5, min_samples = 3) on the remaining U′",
  "for each cluster C with label ≥ 0 do",
  "  (F, s) ← best fingerprint for the centroid of C (active, candidate or dismissed)",
  "  if s ≥ θ − 0.05 then: if F dismissed, suppress C; else Update(F, C) and promote F if |C| ≥ 5",
  "  else F ← Create(C): centroid, spread, tokens, MinHash, category, first episode",
]));
add(P("**Fingerprint model and categoriser.** A fingerprint stores a raw centroid and spread, token counts per family, a 128-permutation MinHash signature (hash functions built on SplitMix64), feature importance as z-scores against the baseline, source, ASN and country counters, episodes, a version history and a hit timeline. Each behaviour has condition lists over centroid features (for example, SYN flood: half-open ratio ≥ 0.7, packets per flow ≤ 3, at least 20 flows/s, random source ports). With E the observable conditions of a list of n conditions and M ⊆ E those satisfied, the confidence is"));
add(eq("γ = (|M| / |E|) · (0.85 + 0.15 |E| / n),   |E| ≥ n/2"));
add(P("rounded to four decimals. The best list wins if γ ≥ 0.75; otherwise the fingerprint is *benign* if the mean |z| of its centroid is below 1 and *unknown anomaly* if not. Matched and unmatched conditions are kept as the explanation."));
add(H3("5.1.5 Similarity, Matching and Episodes"));
add(P("For a live window w and fingerprint F with scaled vectors z~w~ and z~F~, the system combines an anchored cosine with per-family containment of the window's traits in the fingerprint's traits:"));
add(eq("cos*(w, F) = max(0, ⟨[z~w~; η], [z~F~; η]⟩ / (‖[z~w~; η]‖ · ‖[z~F~; η]‖)),   η = 2"));
add(eq("J^⊂^(w, F) = (1/|Φ~w~|) Σ~φ∈Φw~ |T~w~^φ^ ∩ T~F~^φ^| / |T~w~^φ^|"));
add(eq("S(w, F) = (w~n~ · cos* + w~c~ · J^⊂^) / (w~n~ + w~c~),   w~n~ = 0.6, w~c~ = 0.4"));
add(P("The constant anchor dimension η makes low-energy, baseline-like vectors point along the anchor, while strong behaviours are compared by the direction of their deviation, so a replay at a different rate along the same direction keeps a high score. Containment is used instead of plain Jaccard because a 10 s window holds only a small sample of a fingerprint's traits. A window whose best active fingerprint scores S ≥ θ = 0.85 is a **match**; otherwise an Isolation Forest trained on the baseline windows (150 trees, contamination 0.03) may flag it as an **anomaly**, which joins or creates a candidate fingerprint."));
add(P("An **episode** of a fingerprint is a maximal run of matches separated by less than g~e~ = 25 s. When a match opens a new episode ε~k~ with source set I~k~:"));
add(eq("returning(ε~k~) ⇔ k > 1 ∧ I~k~ ∩ ⋃~j<k~ I~j~ = ∅"));
add(P("The behaviour is known but its sources are not, which is the signature of an attacker who rotated infrastructure. Alerts are keyed by (type, fingerprint, episode), deduplicated within 120 s, and their severity rises by one level at 10 and again at 50 hits; returning alerts start at least at *high*. Algorithm 5.4 summarises the per-hop processing."));
add(algorithm("Live matching, episodes and returning detection", [
  "Input: windows 𝒲 at time t; active fingerprints S; Isolation Forest model",
  "for each w ∈ 𝒲 do",
  "  (F, s) ← argmax~F∈S~ S(w, F)",
  "  if s ≥ θ then",
  "    if F has an episode ε with t − ε.end ≤ g~e~ then ε.I ← ε.I ∪ w.I",
  "    else open ε′ with I = w.I and ε′.returning ← condition (5.9)",
  "    raise RETURNING if the episode is returning, else MATCH;  RuleFor(F, ε)",
  "  else if IF(z~w~) < 0 then join or create a candidate fingerprint; raise ANOMALY",
  "  append w to the clustering buffer",
]));
add(H3("5.1.6 Rule Generation and Simulated Firewall"));
add(P("Each (fingerprint, episode) pair receives at most one rule, whose kind depends on the category (Table 5.2). New sources in the same episode extend the rule instead of creating another. The rule is rendered for nftables (sets with timeouts, meters), iptables (ipset, hashlimit, connlimit) and Suricata (threshold, http.uri and http.user_agent content). In *suggest* mode an analyst approves rules; in *auto* mode they activate at once, except unknown-anomaly rules, which are never applied automatically. Allowlisted ranges are removed from every rule target, and the simulated firewall checks the allowlist before any rule, so an allowlisted source is never dropped. Rate rules use token buckets with rate λ and burst 2λ."));
add(table("Rule strategy per behaviour category", ["Category", "Rule kind"], [
  ["SYN / UDP / ICMP flood", "SYN rate limit / UDP port limit / ICMP limit"],
  ["HTTP flood, credential stuffing", "IP-set block with timeout"],
  ["Slowloris", "Connection limit plus source block"],
  ["Scans, SSH/FTP/web brute force, C2", "IP block (IP set above 20 sources)"],
  ["Web probing, post-login shell, malware", "Suricata content rule plus IP block"],
  ["Unknown anomaly", "IP block, suggest-only"],
], [2.6, 3.17]));
add(H3("5.1.7 Evaluator and Web Application"));
add(P("The evaluator assigns each window the majority mapped label of its events and compares it with the detected category, both *online* (at detection time) and *after clustering*. It reports precision, recall, F1, macro F1, confusion matrices, time to detect and time to rule per campaign, and returning-attacker recognition."));
add(P("The backend exposes REST endpoints and a WebSocket that pushes batched updates four times per second. The React frontend has seven views: Replay Control, Live Overview, Fingerprint Explorer, Alerts, Firewall Rules, Evaluation and Settings (Chapter 6). One *docker compose up* starts the backend on port 8000, with the data folder mounted read-only, and the frontend through nginx on port 5173."));
add(H2("5.2 Testing"));
add(P("Testing followed three levels. **Unit tests** check individual modules against small fixtures of each format (20–50 records). **Integration tests** run complete replays through the pipeline and the REST/WebSocket API. **System tests** run the deterministic demo end to end and check its storyline. The frontend has unit tests for colour, formatting and accessibility rules and a smoke test of the production build. All 61 backend test cases and all frontend tests pass (Table 5.3)."));
add(table("Automated test suites", ["Suite", "Tests", "What is verified"], [
  ["test_adapters", "9", "Format detection; CIC 2017/2019 parsing, missing values, timestamps; Cowrie sessions; OpenCanary; Zeek TSV/JSON with IoT-23 labels"],
  ["test_labels", "2", "Every dataset label maps to a behaviour; no-data-source behaviours are marked"],
  ["test_replay", "8", "Timestamp-ordered mixing; independence of step size; compression and label filters; consistent IP remap; returning split; looping; pause"],
  ["test_features", "6", "ObservedEvent carries no labels; volume/protocol features; half-open SYN shape; NaN for missing fields; HTTP and command features; sparse-source grouping"],
  ["test_fingerprint", "4", "Clustering separates main behaviours; explanations; fingerprints mutually distinct; MinHash estimates Jaccard"],
  ["test_returning", "2", "Part B matches part A's fingerprint above θ; returning rule is auto-applied and drops traffic"],
  ["test_rules", "5", "All categories render in three formats; templates; allowlist never targeted or dropped; modes and expiry"],
  ["test_demo", "1", "Demo is deterministic and tells the expected story"],
  ["test_api", "5", "Health, docs and sources; returning replay end to end; user actions; WebSocket ticks; demo controls"],
  ["Frontend (Vitest + smoke)", "5 + 1", "Fixed colour families; at most 7 categorical slots; formatting; severity icon + label; bundle contains every page"],
], [1.45, 0.6, 3.72], { size: 18 }));
add(P("Parametrised cases bring the 42 backend test functions to 61 executed test cases. Table 5.4 lists representative test cases with their expected and actual outcomes."));
add(table("Representative test cases", ["ID", "Test case", "Expected result", "Actual result", "Status"], [
  ["TC1", "Parse cicids2017_sample.csv (50 rows)", "50 flow events; Infinity/NaN as missing; afternoon hours shifted", "As expected", "Pass"],
  ["TC2", "Parse zeek_conn_labeled.log (IoT-23)", "detailed-label used as label; flags from history", "As expected", "Pass"],
  ["TC3", "Inspect ObservedEvent fields", "No label or campaign field present", "No such fields", "Pass"],
  ["TC4", "Replay the same plan with Δ = 0.1, 1, 5 s", "Identical event sequences", "Identical", "Pass"],
  ["TC5", "Remap IPs with a fixed seed", "One original IP → one new IP, stable across runs", "Stable mapping", "Pass"],
  ["TC6", "Cowrie window without TCP flags", "Flag features NaN, not 0", "NaN", "Pass"],
  ["TC7", "MinHash on sets with true Jaccard 1/3", "Estimate within tolerance", "Within tolerance", "Pass"],
  ["TC8", "Returning replay of SSH-Patator", "Part B matches part A fingerprint with S ≥ 0.85; returning alert", "Matched; alert raised", "Pass"],
  ["TC9", "Rule targeting an allowlisted /8", "Allowlisted IPs removed from targets", "Removed", "Pass"],
  ["TC10", "50,000 allowlisted events vs 16 rules", "0 dropped", "0 dropped", "Pass"],
  ["TC11", "Unknown-anomaly rule in auto mode", "Stays suggested", "Suggested", "Pass"],
  ["TC12", "WebSocket during a 100× replay", "Batched ticks with status, events and metrics", "Received", "Pass"],
], [0.5, 1.6, 1.75, 1.15, 0.6], { size: 18 }));

// Chapter 6
add(chapterHead("Project Demonstration"));
add(P("The system is started with one command, *docker compose up --build*, in the project folder; the console is then available at http://localhost:5173 and the interactive API documentation at http://localhost:8000/docs. Without Docker, *make install* followed by *make dev* (or the PowerShell script *scripts/dev.ps1*) starts the same two services. Dataset and honeypot log files are placed in the data folder; when it is empty, the bundled fixtures are used."));
add(P("The deterministic demonstration tells a complete story in about three minutes of replay time: (1) a benign CIC-IDS2017 background calibrates the scaler and the Isolation Forest; (2) part A of the SSH-Patator class streams from its original address, HDBSCAN builds a fingerprint and a rule is suggested; (3) the operator switches to auto-apply (simulated firewall only); (4) part B returns from a remapped address with timestamps shifted to the present, which raises a returning-behaviour alert, activates a block and makes the dropped traffic visible. The screenshots below were taken from the running application."));
add(figure("web_replay_running.png", "Replay Control view during the demonstration at 10× speed", 5.77));
add(P("Figure 6.1 shows the Replay Control view. The status bar shows the replay state, the replay time, the effective speed, the rule mode and the latest narration step. The scripted demo, the returning-attacker panel (source, attack class, split, part-A length, gap and speed) and the custom-mix builder are available on this page, together with the list of indexed data sources and the behaviour coverage of the label table."));
add(figure("web_overview.png", "Live Overview at the end of the demonstration", 5.77));
add(P("The Live Overview (Figure 6.2) summarises the run: 2,123 events, 5 alerts, 10 fingerprints and 58 events blocked by the simulated firewall. The chart stacks events per second by the detected behaviour family of their source — grey for benign, red for unknown-anomaly candidates during the baseline and green for SSH brute force once the fingerprint exists. The dashed green line marks the activation of rule R-0002, after which the black dashed curve shows the dropped traffic."));
add(figure("web_alerts.png", "Alerts view with the returning-behaviour alert expanded", 5.77));
add(P("Figure 6.3 shows the expanded returning-behaviour alert. Its explanation reports the combined score 0.938 = 0.6 × 0.897 (numeric cosine) + 0.4 × 1.000 (trait containment), the strongest shared features (packets per flow, burstiness, SSH ratio) with their live and fingerprint z-scores, the most divergent features, and containment per trait family (service, port, flags, size)."));
add(figure("web_mixed_fingerprints.png", "Fingerprint Explorer after the mixed replay (PCA projection)", 5.77));
add(P("The Fingerprint Explorer (Figure 6.4) projects every window and fingerprint centroid with PCA or t-SNE, coloured by behaviour family. Benign fingerprints cluster together, while floods, scans, brute force, C2 and web probing separate clearly. Selecting a fingerprint opens its radar profile, distinguishing features, traits, episodes and history; fingerprints can be renamed, promoted, dismissed, merged or split."));
add(figure("web_rules.png", "Firewall Rules view with the nftables rendering of a rule", 5.77));
add(P("The Firewall Rules view (Figure 6.5) lists rules by lifecycle state, shows each rule in nftables, iptables or Suricata syntax with its parameters and history, and exports active rules. Below the rules, the allowlist (here 10.0.0.0/8 and an uptime monitor) defines sources that are never blocked."));
add(figure("web_mixed_evaluation_online.png", "Evaluation view after the mixed replay", 5.77));
add(P("The Evaluation view (Figure 6.6) reports attack precision, recall and F1, macro F1, mean time to detect and to rule, and returning-attacker recognition, together with the confusion matrix, per-behaviour scores and the list of ground-truth campaigns. These numbers are analysed in Chapter 7."));

// Chapter 7
add(chapterHead("Result and Discussion"));
add(H2("7.1 Experimental Setup"));
add(P("The full datasets were not available when the experiments were run, so all results use the bundled sample files: CICFlowMeter CSV files with the real CIC-IDS2017 and CIC-DDoS2019 headers (50 and 40 rows), a Cowrie log (28 events), an OpenCanary log (27), an IoT-23-style labelled Zeek TSV (30) and a Zeek JSON log (20). They are synthesised in each tool's real format with labels drawn from the datasets' vocabularies and are looped by the replay engine. The labels are independent of the detector, but the data are small and repetitive, so the numbers below show feasibility rather than operational performance. Two measurement paths were used: (i) the deployed web application, driven through its own REST API by a capture script that also took the screenshots (results W1–W2); and (ii) a headless experiment harness that calls the same pipeline directly for sweeps and ablations (E1–E6). All experiments ran on an Intel Core i5-1235U laptop with 15.7 GB RAM under Windows 11 with default settings (W = 10 s, H = 5 s, θ = 0.85, w~n~ : w~c~ = 0.6 : 0.4)."));
add(H2("7.2 Results Measured in the Web Application"));
add(P("Table 7.1 summarises the two scenarios run in the application. **W1** is the scripted demonstration at 10×. **W2** is an eight-slice mix of all six sample files at 100× with the rule mode on auto-apply."));
add(table("Scores measured in the web application", ["Measure", "W1 demo (10×)", "W2 mixed (100×, auto)"], [
  ["Events / dropped by firewall", "2,123 / 58", "7,528 / 243"],
  ["Labelled windows", "977", "805"],
  ["Fingerprints (non-benign)", "10 (1)", "18 (9)"],
  ["Alerts / active rules", "5 / 1", "17 / 8"],
  ["TP / FP / FN / TN", "7 / 4 / 6 / 960", "39 / 0 / 10 / 756"],
  ["Attack precision / recall", "0.636 / 0.538", "1.000 / 0.796"],
  ["Attack F1", "0.583", "0.886"],
  ["Macro F1 online / after clustering", "0.785 / 0.980", "0.458 / 0.995"],
  ["Accuracy online / after clustering", "0.768 / 0.999", "0.770 / 0.998"],
  ["Mean time to detect / to rule", "20.0 s / 17.5 s", "10.0 s / 30.0 s"],
  ["Returning attacker recognised / alerted", "1 of 1 / 1 of 1", "—"],
], [2.5, 1.6, 1.67], { align: [AlignmentType.LEFT, AlignmentType.CENTER, AlignmentType.CENTER] }));
add(P("In **W1**, part B of the SSH-Patator class was recognised in its first five-second window from a new address: its time to detect and to rule were both 5.0 s, against 35.0 s and 30.0 s for part A, which had to wait for clustering. The returning alert had a score of 0.938, and the episode rule dropped 58 of the 63 returning events (92%). Precision is 0.636 because four benign windows raised low-severity anomaly candidates during the baseline; after clustering, all 964 benign windows and 12 of 13 SSH windows are attributed correctly."));
add(figure("web_mixed_cm_online.png", "W2 confusion matrix at detection time (online), as rendered by the application", 5.0));
add(figure("web_mixed_cm_final.png", "W2 confusion matrix after clustering, as rendered by the application", 5.0));
add(P("Figures 7.1 and 7.2 show the W2 confusion matrices. Rows are true behaviours, columns are detected categories; cells hold window counts, and shading is normalised per row. **No attack window was ever assigned to the wrong attack class or to benign, and no benign window to an attack.** All online errors fall into two columns: *Unknown anomaly* holds 28 attack windows that the Isolation Forest flagged before a fingerprint for their behaviour existed (detected as attacks but not yet categorised), and *Unclassified* holds 147 benign and 10 attack windows seen before the first clustering pass. After clustering the matrix is nearly diagonal: only one benign and one SSH window remain unclassified, giving a macro F1 of 0.995."));
add(table("W2 per-behaviour scores", ["Behaviour", "Support", "Recall (online)", "F1 (online)", "Recall (final)", "F1 (final)"], [
  ["Benign", "756", "0.806", "0.892", "0.999", "0.999"],
  ["Botnet / C2", "7", "0.286", "0.444", "1.000", "1.000"],
  ["Port scan (fast)", "8", "0.250", "0.400", "1.000", "1.000"],
  ["SSH brute force", "17", "0.176", "0.300", "0.941", "0.970"],
  ["SYN flood", "7", "0.143", "0.250", "1.000", "1.000"],
  ["UDP flood", "10", "0.300", "0.462", "1.000", "1.000"],
  ["Macro (precision = 1.000)", "805", "0.327", "0.458", "0.990", "0.995"],
], [1.75, 0.7, 0.85, 0.8, 0.85, 0.82], { align: [AlignmentType.LEFT, ...Array(5).fill(AlignmentType.CENTER)] }));
add(table("W2 ground-truth campaigns", ["Campaign (label)", "Behaviour", "Events", "Dropped", "TTD", "TTR"], [
  ["CIC-DDoS2019 Syn", "SYN flood", "3,000", "0", "5 s", "35 s"],
  ["CIC-DDoS2019 DrDoS_DNS", "UDP flood", "2,250", "0", "5 s", "40 s"],
  ["CIC-IDS2017 SSH-Patator", "SSH brute force", "96", "30", "10 s", "35 s"],
  ["Cowrie (label override)", "SSH brute force", "168", "113", "25 s", "20 s"],
  ["IoT-23 C&C-HeartBeat", "Botnet / C2", "72", "34", "10 s", "30 s"],
  ["IoT-23 HorizontalPortScan", "Port scan (fast)", "180", "48", "5 s", "35 s"],
  ["OpenCanary (unlabelled)", "—", "162", "18", "—", "15 s"],
  ["CIC-IDS2017 BENIGN (480 IPs)", "Benign", "1,600", "0", "—", "—"],
], [2.0, 1.25, 0.65, 0.7, 0.55, 0.62], { align: [AlignmentType.LEFT, AlignmentType.LEFT, ...Array(4).fill(AlignmentType.CENTER)] }));
add(P("Every labelled attack campaign was detected within 5–25 s of its first event and received a rule within 20–40 s (Table 7.3). Enforcement dropped 27–67% of the events of the brute-force, scan and C2 campaigns. The SYN and UDP flood slices are short (about 28 s and 42 s) and their rate-limit rules became active after 35 s and 40 s, so almost no flood traffic was left to drop."));
add(P("**Effect of enforcement.** The headless run of the same mix in suggest mode evaluated 836 windows with 69 true positives and 11 false negatives (recall 0.863). Under auto-apply, the 243 dropped events removed exactly 31 attack windows (836 − 805), all after a rule had been activated. The remaining attack windows are disproportionately early ones, observed before any fingerprint existed, so recall falls to 0.796 while precision stays at 1.000. Window-level scores of a system that enforces its own decisions therefore understate its effect, and dropped-event counts should be reported alongside them."));
add(H2("7.3 Returning-Attacker Recognition"));
add(P("The returning-attacker plan was run for every labelled attack class in the samples, with split fractions φ ∈ {0.3, 0.5, 0.7} and two remap seeds — 42 runs in all. Part B matched the fingerprint built from part A, although every source address had changed, in **40 of 42 runs**, each time with a returning-behaviour alert. The mean similarity of the first returning match was 0.955 (range 0.885–0.990), the alert came on average 6.8 s after part B started, and auto-applied rules dropped 87.7% of part-B events. Both failures were PortScan with φ = 0.3, where part A contained only 2 of the 8 sample records and never formed a cluster (Figure 7.3, Table 7.4)."));
add(figure("fig_returning.png", "Similarity of the first returning match per attack class (6 runs each)", 5.77));
add(table("Returning-attacker recognition per class", ["Class (source)", "Recognised", "Mean S (min)", "Delay", "Drop", "Category"], [
  ["SSH-Patator (2017)", "6/6", "0.944 (0.885)", "5.0 s", "0.85", "SSH brute force"],
  ["FTP-Patator (2017)", "6/6", "0.971 (0.961)", "5.0 s", "0.92", "FTP brute force"],
  ["PortScan (2017)", "4/6", "0.974 (0.972)", "5.0 s", "0.75", "C2 (wrong)"],
  ["Syn (2019)", "6/6", "0.968 (0.956)", "5.0 s", "0.91", "C2 (wrong)"],
  ["DrDoS_DNS (2019)", "6/6", "0.968 (0.957)", "16.7 s", "0.73", "C2 (wrong)"],
  ["Horizontal scan (IoT-23)", "6/6", "0.942 (0.928)", "5.0 s", "0.91", "SSH b.f. (wrong)"],
  ["C&C-HeartBeat (IoT-23)", "6/6", "0.924 (0.920)", "5.0 s", "0.92", "C2"],
  ["All", "40/42", "0.955 (0.885)", "6.8 s", "0.88", "3 of 7 classes"],
], [1.7, 0.8, 1.05, 0.6, 0.55, 1.07], { size: 18, align: [AlignmentType.LEFT, ...Array(4).fill(AlignmentType.CENTER), AlignmentType.LEFT] }));
add(P("The rule-based categoriser, however, assigned the expected category in only 3 of 7 classes (SSH, FTP and C&C). The returning plan compresses part A to a fixed 60 s regardless of its original rate, so absolute-rate conditions see rates the original traffic never had: a looped SYN slice at about one flow per second looks like low-rate periodic beaconing. In the mixed run, where SYN traffic keeps its sample rate, it was categorised correctly. Recognition itself does not depend on the category, because it uses the similarity score, but the label shown to an analyst does."));
add(H2("7.4 Ablation Study"));
add(P("Figure 7.4 varies one design choice at a time on the mixed replay (suggest mode) and on the seven returning cases at φ = 0.5. Precision was 1.000 in every variant."));
add(figure("fig_ablation.png", "Ablation study: attack F1 and macro F1 per variant", 5.77));
add(bullets([
  "**Categorical containment alone** slightly raised attack F1 (0.940) but recognised only 5 of 7 returning attackers: remapping changes no token, so containment is high for every window of an already-seen service.",
  "**Numeric cosine alone** recognised all 7 at a slightly lower F1 (0.912); the combination keeps both properties.",
  "**The anchor dimension** made no measurable difference on this data (mean score 0.961 vs 0.964); its intended effect concerns low-energy benign windows, which the small benign sample does not exercise.",
  "**Raising θ** to 0.90 reduced the after-clustering macro F1 from 0.995 to 0.835, and at 0.95 two returning attackers were missed; lowering it to 0.75–0.80 changed nothing measurable.",
  "**DBSCAN** in place of HDBSCAN lowered attack recall from 0.863 to 0.650–0.787 and online macro F1 from 0.626 to 0.400–0.438, consistent with the density argument of Section 5.1.4.",
]));
add(H2("7.5 Performance"));
add(table("Measured throughput and latency", ["Measurement", "Result"], [
  ["End-to-end headless pipeline", "9,187 events/s (197× real time)"],
  ["Feature extraction per hop (mean / P95)", "6.9 / 18.0 ms"],
  ["Live matching per hop (mean / P95)", "11.6 / 18.0 ms"],
  ["Clustering pass (mean / P95, 85 runs)", "2.7 / 5.0 ms"],
  ["HDBSCAN on 250 / 500 / 1,000 / 2,000 windows", "0.011 / 0.031 / 0.091 / 0.383 s"],
  ["Simulated firewall with 16 active rules", "108,849 events/s"],
  ["Allowlisted events dropped", "0 of 50,000"],
  ["Rule rendering in three formats", "≤ 0.03 ms per rule"],
  ["Live API latency during a 100× replay", "17–72 ms"],
], [3.2, 2.57], { align: [AlignmentType.LEFT, AlignmentType.CENTER] }));
add(P("The headless pipeline processed 60,980 events of a 1,306 s replay in 6.64 s. HDBSCAN time grows roughly quadratically with the buffer size (Figure 7.5), which is why the clustering buffer is capped at 2,500 windows by default. In the live application, with SQLite persistence and WebSocket streaming at 100×, REST requests were answered in 17–72 ms."));
add(figure("fig_hdbscan.png", "HDBSCAN clustering time against buffer size", 4.6));
add(H2("7.6 Demonstration Timeline"));
add(P("Figure 7.6 plots the headless run of the W1 scenario in 5 s bins; its event and drop counts are identical to those measured in the application. The baseline was calibrated on 144 windows at 30 s, the SSH fingerprint and its suggested rule formed at 60 s, part B started at 110.2 s, and about 5 s later the returning alert fired, the rule was applied and traffic from the new source began to be dropped."));
add(figure("fig_timeline.png", "Demonstration timeline: events per second by detected category and dropped events", 5.77));
add(H2("7.7 Discussion"));
add(P("**Behaviour as the unit of response.** Changing every source address left the fingerprint match intact in 40 of 42 runs, and the episode rule turned the match into an actionable alert within one or two hops. This supports the view that behavioural descriptors survive infrastructure rotation, and shows that a fingerprint episode is a practical unit for rules: more stable than an address, yet specific enough to choose between a block, a rate limit and a content rule."));
add(P("**Detection versus categorisation.** The confusion matrices separate two questions that a single accuracy figure conflates: *is this window an attack?* and *which behaviour is it?* The first is answered almost immediately (precision 1.000, time to detect 5–25 s); the second waits for a fingerprint to exist. The gap between online (0.458) and after-clustering (0.995) macro F1 is therefore a latency, not a confusion. Carrying a fingerprint library over from earlier runs would remove it for known behaviours, which is exactly the returning-attacker case."));
add(P("**Deterministic first.** All decisions are rule- or similarity-based; HDBSCAN and the Isolation Forest only propose structure, and every decision carries an explanation. This follows the evidence that deterministic layers carry most of the measured accuracy in honeypot analysis " + c("oliveira2026") + ". The ablation points the same way: the categorical term helps separate behaviours but cannot recognise a returning attacker on its own."));
add(P("**Limitations.** The samples are synthesised, small and looped, so absolute scores — especially the per-class precision of 1.0 and the near-diagonal matrices — overstate what real traffic will yield. Real CIC data reuses one attacker address across classes, so per-IP windows can mix behaviours. Absolute rate thresholds in the categoriser are fragile under time compression and should be expressed relative to the baseline or learned. The study did not measure results on the full datasets, robustness to adaptive adversaries who shape traffic into benign clusters, behaviour on live traffic, or consistency of generated rules with an existing firewall policy."));
add(H2("7.8 Cost Analysis"));
add(P("Table 7.6 summarises the cost of developing and running the system. All software and data are free and open source, and no paid API or cloud service is used, so the direct cost of the project is nil."));
add(table("Cost analysis", ["Item", "Choice", "Cost"], [
  ["Development hardware", "Existing student laptop", "₹0 (no purchase)"],
  ["Backend and ML libraries", "Python, FastAPI, scikit-learn, pandas, NumPy (open source)", "₹0"],
  ["Frontend libraries", "React, Vite, Tailwind CSS, Recharts (open source)", "₹0"],
  ["Datasets", "CIC-IDS2017, CIC-DDoS2019, IoT-23 (free for research)", "₹0"],
  ["Honeypot software (data sources)", "Cowrie, OpenCanary, Zeek (open source)", "₹0"],
  ["GeoIP", "Bundled offline mock", "₹0"],
  ["Packaging and deployment", "Docker, Docker Compose, nginx (open source)", "₹0"],
  ["External APIs / cloud", "None required", "₹0"],
  ["Total direct cost", "", "₹0"],
], [1.9, 2.87, 1.0]));

// Chapter 8
add(chapterHead("Conclusion"));
add(P("This project designed, implemented and evaluated a reproducible, label-isolated system that turns honeypot logs and labelled network flows into behavioural fingerprints, recognises the same behaviour when it returns from new addresses, and generates staged, allowlist-safe firewall rules in three formats. Four adapters bring CICFlowMeter, Cowrie, OpenCanary and Zeek telemetry into one schema; a deterministic replay engine makes every experiment repeatable and provides a returning-attacker mode; 49 flow-aware features with explicit missing-value semantics feed HDBSCAN fingerprinting; and an anchored cosine-plus-containment similarity with episode tracking detects returning behaviour. A web console exposes every step with explanations, and an evaluator measures the system against labels that the detector never sees."));
add(P("Measured in the running application on sample data, the system recognised the returning attacker of the demonstration within one five-second window and blocked 92% of its returning events. On an eight-source mixed replay under automatic enforcement it reached attack precision 1.000 and recall 0.796, with a confusion matrix that is nearly diagonal after clustering. In a headless sweep it recognised returning attackers in 40 of 42 replays, and it processed about 9,000 events per second on a laptop. The main weakness found is the rule-based categoriser, which named only 3 of 7 returning classes correctly under time compression."));
add(P("**Future work** follows directly from the limitations:"));
add(bullets([
  "Run the experiment harness on the full CIC-IDS2017, CIC-DDoS2019 and IoT-23 datasets and on live Cowrie, OpenCanary and Zeek feeds.",
  "Replace absolute-rate conditions with baseline-relative or learned thresholds, keeping the hand-written rules as explanations.",
  "Carry fingerprint libraries across runs to close the gap between online and after-clustering categorisation.",
  "Check generated rules for consistency with an existing firewall policy and add staged rollback before real enforcement.",
  "Evaluate robustness against adaptive adversaries who shape traffic into benign clusters or poison the clustering buffer.",
]));

// References
const refPage = () => {
  const out = [];
  chapter += 1;
  out.push(new Paragraph({ children: [new TextRun({ text: `CHAPTER ${chapter}`, bold: true, size: 32, font: FONT })], alignment: C, pageBreakBefore: true, spacing: { after: 120, line: 360 } }));
  out.push(new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: `${chapter}. REFERENCES`, font: FONT })], alignment: C, spacing: { after: 240, line: 360 } }));
  order.forEach((k, i) => out.push(new Paragraph({ alignment: AlignmentType.LEFT, spacing: { line: LINE, after: 100 },
    indent: { left: 560, hanging: 560 }, children: runs(`[${i + 1}]\t${REFS[k]}`) , tabStops: [{ type: TabStopType.LEFT, position: 560 }] })));
  return out;
};

// Appendix
const SIM = fs.readFileSync("E:/IDS/honeypot-fingerprint/backend/app/fingerprint/similarity.py", "utf8").split("\n").slice(27, 77).join("\n");
const MATCH = fs.readFileSync("E:/IDS/honeypot-fingerprint/backend/app/detection/matcher.py", "utf8").split("\n");
const NFT = fs.readFileSync("E:/IDS/honeypot-fingerprint/backend/app/rules/templates.py", "utf8").split("\n").slice(23, 44).join("\n");
const COMPOSE = fs.readFileSync("E:/IDS/honeypot-fingerprint/docker-compose.yml", "utf8").trim();
const appendix = [
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, alignment: C, spacing: { after: 240, line: 360 },
    children: [new TextRun({ text: "APPENDIX A – SAMPLE CODE", font: FONT })] }),
  P("This appendix reproduces selected source code of the system. The complete source, tests, fixtures and experiment scripts accompany this report."),
  ...code(SIM, "A.1 Anchored cosine similarity and trait containment (backend/app/fingerprint/similarity.py)"),
  ...code(MATCH.slice(47, 61).join("\n"), "A.2 Episode tracking and returning-behaviour test (backend/app/detection/matcher.py)"),
  ...code(MATCH.slice(85, 112).join("\n") + "\n        ...", "A.3 Live matching of windows against fingerprints (backend/app/detection/matcher.py, abridged)"),
  ...code(NFT + "\n    ...", "A.4 Rendering a rule as nftables text (backend/app/rules/templates.py, abridged)"),
  ...code(COMPOSE, "A.5 One-command deployment (docker-compose.yml)"),
];

// ------------------------------------------------------------------ document
const footer = (fmt) => new Footer({ children: [new Paragraph({ alignment: C, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 22 })] })] });
const margins = { top: 1440, bottom: 1440, left: 2160, right: 1440 };
const page = { size: { width: 11906, height: 16838 }, margin: margins };

const references = refPage();
const doc = new Document({
  creator: "Saksham Mishra, Sahil Mohril, Ramyash Gupta",
  title: TITLE,
  description: "BCSE497J Project-I report",
  features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: BODY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: FONT, color: "000000" }, paragraph: { spacing: { before: 0, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: FONT, color: "000000" }, paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: FONT, color: "000000" }, paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 2 } },
      { id: "FigCaption", name: "FigCaption", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 20, font: FONT, bold: true }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 60, after: 240 } } },
      { id: "TabCaption", name: "TabCaption", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 20, font: FONT, bold: true }, paragraph: { alignment: AlignmentType.CENTER, spacing: { before: 200, after: 80 }, keepNext: true } },
    ],
  },
  numbering: { config: [
    { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 540, hanging: 300 } } } }] },
    { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 540, hanging: 360 } } } }] },
  ] },
  sections: [
    { properties: { page }, children: titlePage },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.LOWER_ROMAN } }, type: SectionType.NEXT_PAGE },
      footers: { default: footer() },
      children: [...declaration, pageBreak(), ...certificate, pageBreak(), ...ack, pageBreak(), ...tocPages, pageBreak(),
        ...abbrPage, pageBreak(), ...symPage, pageBreak(), ...abstractPage] },
    { properties: { page: { ...page, pageNumbers: { start: 1, formatType: NumberFormat.DECIMAL } }, type: SectionType.NEXT_PAGE },
      footers: { default: footer() }, children: [...ch, ...references, ...appendix] },
  ],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(process.argv[2], buf); console.log("wrote", process.argv[2], "refs", order.length); });
