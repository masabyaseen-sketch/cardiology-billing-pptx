const pptxgen = require("/home/claude/.npm-global/lib/node_modules/pptxgenjs");
const React = require("/home/claude/.npm-global/lib/node_modules/react");
const ReactDOMServer = require("/home/claude/.npm-global/lib/node_modules/react-dom/server");
const sharp = require("/home/claude/.npm-global/lib/node_modules/sharp");
const icons = require("/home/claude/.npm-global/lib/node_modules/react-icons/fa");
const mdIcons = require("/home/claude/.npm-global/lib/node_modules/react-icons/md");

// ─── Color Palette ───────────────────────────────────────────
const C = {
  navy:      "0A2342",   // dark navy – title slides
  blue:      "1565C0",   // primary blue
  lightBlue: "1E88E5",   // accent blue
  teal:      "00796B",   // teal for highlights
  red:       "C62828",   // alert red
  white:     "FFFFFF",
  offWhite:  "F4F7FC",
  lightGray: "E8EDF5",
  midGray:   "90A4AE",
  darkGray:  "37474F",
  gold:      "F9A825",
  green:     "2E7D32",
};

// ─── Icon Helper ─────────────────────────────────────────────
function renderIconSvg(IconComponent, color = "#FFFFFF", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}
async function iconB64(IconComponent, color, size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ─── Shadow helper ───────────────────────────────────────────
const makeShadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 3, angle: 45, opacity: 0.13 });

// ─── Build Presentation ──────────────────────────────────────
async function build() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = "Cardiology Medical Billing – Comprehensive Guide";

  // Pre-render icons
  const iHeart   = await iconB64(icons.FaHeartbeat,     "#FFFFFF");
  const iDollar  = await iconB64(icons.FaDollarSign,    "#FFFFFF");
  const iClipboard= await iconB64(icons.FaClipboardList, "#FFFFFF");
  const iShield  = await iconB64(icons.FaShieldAlt,     "#FFFFFF");
  const iCheck   = await iconB64(icons.FaCheckCircle,   "#FFFFFF");
  const iClock   = await iconB64(icons.FaClock,         "#FFFFFF");
  const iSearch  = await iconB64(icons.FaSearch,        "#FFFFFF");
  const iFile    = await iconB64(icons.FaFileAlt,       "#FFFFFF");
  const iUser    = await iconB64(icons.FaUserMd,        "#FFFFFF");
  const iChart   = await iconB64(icons.FaChartBar,      "#FFFFFF");
  const iHospital= await iconB64(icons.FaHospital,      "#FFFFFF");
  const iExclaim = await iconB64(icons.FaExclamationTriangle, "#FFFFFF");
  const iSteth   = await iconB64(icons.FaStethoscope,   "#FFFFFF");
  const iList    = await iconB64(icons.FaListAlt,       "#FFFFFF");
  const iKey     = await iconB64(icons.FaKey,           "#FFFFFF");

  // ═══════════════════════════════════════════════════════════
  // SLIDE 1 – COVER
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };

    // left accent block
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.45, h: 5.625, fill: { color: C.blue } });

    // EKG-like decorative line
    s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 3.65, w: 9.55, h: 0.03, fill: { color: C.lightBlue, transparency: 40 } });

    // Heart icon large
    s.addImage({ data: await iconB64(icons.FaHeartbeat, "#1E88E5", 512), x: 7.0, y: 0.5, w: 2.6, h: 2.6 });

    s.addText("CARDIOLOGY", {
      x: 0.65, y: 0.55, w: 6.8, h: 0.7,
      fontSize: 13, bold: true, color: C.lightBlue, charSpacing: 8, fontFace: "Calibri"
    });
    s.addText("Medical Billing\nComprehensive Guide", {
      x: 0.65, y: 1.15, w: 7.2, h: 1.6,
      fontSize: 40, bold: true, color: C.white, fontFace: "Calibri", lineSpacingMultiple: 1.15
    });
    s.addText("Billing Operations · AR Management · Eligibility & Benefits\nPrior Authorization · CPT Codes · POS Settings", {
      x: 0.65, y: 2.8, w: 8.5, h: 0.85,
      fontSize: 13, color: C.midGray, fontFace: "Calibri", lineSpacingMultiple: 1.4
    });

    s.addShape(pres.shapes.RECTANGLE, { x: 0.65, y: 3.85, w: 8.8, h: 0.65,
      fill: { color: C.blue, transparency: 80 }, shadow: makeShadow() });
    s.addText("Prepared for: Cardiology Specialist Meeting  |  Confidential & Proprietary", {
      x: 0.65, y: 3.85, w: 8.8, h: 0.65,
      fontSize: 11, color: C.lightGray, align: "center", valign: "middle", fontFace: "Calibri"
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 2 – AGENDA / TABLE OF CONTENTS
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("AGENDA", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 20, bold: true, color: C.white, valign: "middle", fontFace: "Calibri", charSpacing: 6 });
    s.addImage({ data: iClipboard, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const topics = [
      ["01", "Company Overview & Speciality Expertise"],
      ["02", "Cardiology Sub-Specialities"],
      ["03", "Verification of Eligibility & Benefits (VOE/VOB)"],
      ["04", "Prior Authorization (PA) Workflow"],
      ["05", "Key CPT Codes – Cardiology"],
      ["06", "Common Procedures & Clinical Context"],
      ["07", "Place of Service (POS) Settings"],
      ["08", "Billing Best Practices & Modifiers"],
      ["09", "Accounts Receivable (AR) Management"],
      ["10", "Denial Management & Appeals"],
      ["11", "Compliance & Documentation Tips"],
      ["12", "Q&A / Next Steps"],
    ];

    const col1 = topics.slice(0, 6);
    const col2 = topics.slice(6);

    col1.forEach((t, i) => {
      const y = 0.95 + i * 0.73;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.35, y, w: 4.45, h: 0.62,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.06 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.35, y, w: 0.45, h: 0.62,
        fill: { color: C.blue }, rectRadius: 0.06 });
      s.addText(t[0], { x: 0.35, y, w: 0.45, h: 0.62, fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(t[1], { x: 0.85, y: y + 0.05, w: 3.85, h: 0.5, fontSize: 11, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });

    col2.forEach((t, i) => {
      const y = 0.95 + i * 0.73;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.2, y, w: 4.45, h: 0.62,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.06 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.2, y, w: 0.45, h: 0.62,
        fill: { color: C.teal }, rectRadius: 0.06 });
      s.addText(t[0], { x: 5.2, y, w: 0.45, h: 0.62, fontSize: 11, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(t[1], { x: 5.7, y: y + 0.05, w: 3.85, h: 0.5, fontSize: 11, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 3 – COMPANY OVERVIEW
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("COMPANY OVERVIEW & EXPERTISE", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 18, bold: true, color: C.white, valign: "middle", fontFace: "Calibri", charSpacing: 3 });
    s.addImage({ data: iHospital, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const boxes = [
      { icon: iHeart,    title: "Cardiology",              sub: "Interventional &\nNon-Interventional",       col: C.red },
      { icon: iSteth,    title: "Cardiovascular\nDiseases", sub: "CHF, CAD, Arrhythmia\nHypertension",         col: C.blue },
      { icon: iChart,    title: "Diagnostic\nImaging",     sub: "Echo, Nuclear, CT\nAngiography, MRI",        col: C.teal },
      { icon: iHospital, title: "Multi-Site\nBilling",     sub: "Hospital, Clinic\nASC, Telehealth",          col: C.navy },
      { icon: iDollar,   title: "Revenue Cycle\nMgmt",     sub: "End-to-end RCM\nfor all payer types",        col: C.green },
      { icon: iShield,   title: "Compliance &\nAuditing",  sub: "HIPAA, OIG\nRAC Audit ready",                col: C.gold },
    ];

    boxes.forEach((b, i) => {
      const col = i < 3 ? i : i - 3;
      const row = i < 3 ? 0 : 1;
      const x = 0.35 + col * 3.1;
      const y = 0.95 + row * 2.2;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 2.9, h: 2.0,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.1, y: y + 0.1, w: 0.7, h: 0.7,
        fill: { color: b.col }, rectRadius: 0.1 });
      s.addImage({ data: b.icon, x: x + 0.18, y: y + 0.18, w: 0.35, h: 0.35 });
      s.addText(b.title, { x: x + 0.1, y: y + 0.85, w: 2.7, h: 0.55,
        fontSize: 13, bold: true, color: C.navy, fontFace: "Calibri", align: "center" });
      s.addText(b.sub, { x: x + 0.1, y: y + 1.37, w: 2.7, h: 0.55,
        fontSize: 10, color: C.darkGray, fontFace: "Calibri", align: "center", lineSpacingMultiple: 1.3 });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 4 – CARDIOLOGY SUB-SPECIALITIES
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("CARDIOLOGY SUB-SPECIALITIES", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 18, bold: true, color: C.white, valign: "middle", fontFace: "Calibri", charSpacing: 3 });

    const subs = [
      { title: "Interventional\nCardiology", items: ["PCI / Stenting", "Balloon Angioplasty", "TAVI/TAVR", "Atherectomy", "Intra-aortic Balloon Pump"] },
      { title: "Non-Interventional\nCardiology", items: ["Echocardiography", "Stress Testing", "Holter/Event Monitoring", "Electrophysiology", "Heart Failure Mgmt"] },
      { title: "Cardiovascular\nDiseases", items: ["Coronary Artery Disease", "Congestive Heart Failure", "Atrial Fibrillation", "Hypertension Mgmt", "Peripheral Vascular Dis."] },
      { title: "Diagnostic\nImaging", items: ["Cardiac CT / CTA", "Nuclear Cardiology", "Cardiac MRI", "Transesophageal Echo", "Vascular Ultrasound"] },
    ];

    subs.forEach((sub, i) => {
      const x = 0.3 + i * 2.38;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 0.9, w: 2.2, h: 4.45,
        fill: { color: "132B4E" }, rectRadius: 0.1 });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 0.9, w: 2.2, h: 0.9,
        fill: { color: C.blue } });
      s.addText(sub.title, { x, y: 0.9, w: 2.2, h: 0.9, fontSize: 12, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri", lineSpacingMultiple: 1.2 });
      sub.items.forEach((item, j) => {
        const iy = 1.95 + j * 0.62;
        s.addShape(pres.shapes.OVAL, { x: x + 0.18, y: iy + 0.14, w: 0.12, h: 0.12, fill: { color: C.gold } });
        s.addText(item, { x: x + 0.36, y: iy, w: 1.7, h: 0.5, fontSize: 10, color: C.offWhite, fontFace: "Calibri", valign: "middle" });
      });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 5 – VERIFICATION OF ELIGIBILITY & BENEFITS
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("VERIFICATION OF ELIGIBILITY & BENEFITS (VOE/VOB)", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 16, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iSearch, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    // Left column – What to verify
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.3, y: 0.9, w: 4.4, h: 4.45,
      fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
    s.addText("WHAT TO VERIFY", { x: 0.3, y: 0.9, w: 4.4, h: 0.5,
      fontSize: 13, bold: true, color: C.blue, align: "center", valign: "middle", fontFace: "Calibri" });

    const voeItems = [
      ["Active Coverage", "Confirm plan is active on DOS"],
      ["Deductible Status", "Individual/family; YTD met amount"],
      ["Out-of-Pocket Max", "Remaining balance for patient"],
      ["Copay / Coinsurance", "Specialist visit vs. procedure rate"],
      ["Cardiology Benefits", "Specific coverage: echo, nuclear, cath"],
      ["In vs Out-of-Network", "Verify provider participation status"],
      ["Referral Required", "PCP referral needed? HMO plans"],
      ["Coordination of Benefits", "Primary vs secondary payer"],
    ];

    voeItems.forEach((item, i) => {
      const y = 1.5 + i * 0.48;
      s.addShape(pres.shapes.OVAL, { x: 0.5, y: y + 0.12, w: 0.1, h: 0.1, fill: { color: C.blue } });
      s.addText(item[0], { x: 0.68, y, w: 1.5, h: 0.42, fontSize: 10, bold: true, color: C.navy, fontFace: "Calibri", valign: "middle" });
      s.addText(item[1], { x: 2.2, y, w: 2.35, h: 0.42, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", valign: "middle" });
    });

    // Right column – Key Questions
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.0, y: 0.9, w: 4.7, h: 4.45,
      fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
    s.addText("KEY QUESTIONS TO ASK PAYER", { x: 5.0, y: 0.9, w: 4.7, h: 0.5,
      fontSize: 13, bold: true, color: C.teal, align: "center", valign: "middle", fontFace: "Calibri" });

    const qaItems = [
      "Is the patient's plan active as of [DOS]?",
      "What is the patient's deductible and how much has been met?",
      "Is [CPT Code] covered under this plan?",
      "What is the copay/coinsurance for specialty/procedures?",
      "Is prior authorization required for this service?",
      "Is our provider in-network with this plan?",
      "Are there any benefit limitations or exclusions for cardiology?",
      "Is a referral required and is one on file?",
      "What is the timely filing deadline for this payer?",
    ];

    qaItems.forEach((q, i) => {
      const y = 1.5 + i * 0.42;
      s.addImage({ data: await iconB64(icons.FaQuestionCircle, "#1565C0"), x: 5.15, y: y + 0.04, w: 0.25, h: 0.25 });
      s.addText(q, { x: 5.48, y, w: 4.1, h: 0.4, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", valign: "middle" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 6 – PRIOR AUTHORIZATION
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("PRIOR AUTHORIZATION (PA) – WORKFLOW & KEY REQUIREMENTS", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iShield, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    // PA Workflow Steps
    const steps = [
      { n: "1", label: "Identify PA\nRequirement",  desc: "Check payer portal or call. Verify if CPT requires auth." },
      { n: "2", label: "Gather Clinical\nDocumentation", desc: "Diagnosis, clinical notes, prior treatments, imaging." },
      { n: "3", label: "Submit PA\nRequest",         desc: "Fax, online portal or phone; include NPI & patient info." },
      { n: "4", label: "Follow Up\n24-72 hrs",       desc: "Track reference# and decision timeline per payer." },
      { n: "5", label: "Document Auth\n#",            desc: "Record auth #, dates, units/visits approved." },
    ];

    const startX = 0.3;
    steps.forEach((st, i) => {
      const x = startX + i * 1.88;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 0.88, w: 1.65, h: 1.6,
        fill: { color: C.blue }, rectRadius: 0.1 });
      s.addShape(pres.shapes.OVAL, { x: x + 0.55, y: 0.93, w: 0.55, h: 0.55,
        fill: { color: C.white } });
      s.addText(st.n, { x: x + 0.55, y: 0.93, w: 0.55, h: 0.55, fontSize: 16, bold: true, color: C.blue, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(st.label, { x, y: 1.55, w: 1.65, h: 0.55, fontSize: 10, bold: true, color: C.white, align: "center", fontFace: "Calibri", lineSpacingMultiple: 1.2 });
      // Arrow
      if (i < 4) {
        s.addShape(pres.shapes.RECTANGLE, { x: x + 1.65, y: 1.5, w: 0.23, h: 0.05, fill: { color: C.midGray } });
      }
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.6, w: 1.65, h: 0.9,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.08 });
      s.addText(st.desc, { x: x + 0.08, y: 2.62, w: 1.5, h: 0.85, fontSize: 9, color: C.darkGray, fontFace: "Calibri", lineSpacingMultiple: 1.25, valign: "middle" });
    });

    // Services requiring PA table
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.3, y: 3.62, w: 9.4, h: 1.65,
      fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
    s.addText("COMMON CARDIOLOGY SERVICES REQUIRING PA", { x: 0.3, y: 3.62, w: 9.4, h: 0.42,
      fontSize: 11, bold: true, color: C.navy, align: "center", valign: "middle", fontFace: "Calibri" });

    const paServices = [
      ["Nuclear Stress Test", "78451–78454"],
      ["Cardiac Catheterization", "93454–93461"],
      ["ECHO – TEE", "93312–93317"],
      ["Holter Monitor (>48h)", "93243–93247"],
      ["PCI / Stenting", "92920–92944"],
      ["TAVR/TAVI", "33361–33366"],
      ["Cardiac MRI", "75557–75565"],
    ];

    paServices.forEach((ps, i) => {
      const x = 0.48 + i * 1.33;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 4.1, w: 1.18, h: 1.0,
        fill: { color: C.lightGray }, rectRadius: 0.07 });
      s.addText(ps[0], { x, y: 4.12, w: 1.18, h: 0.52, fontSize: 9, bold: true, color: C.navy, align: "center", valign: "middle", fontFace: "Calibri", lineSpacingMultiple: 1.15 });
      s.addText(ps[1], { x, y: 4.65, w: 1.18, h: 0.35, fontSize: 9, color: C.blue, align: "center", fontFace: "Calibri", valign: "middle" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 7 – KEY CPT CODES (Cardiology) – Page 1
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("KEY CPT CODES – EVALUATION, MANAGEMENT & ECHOCARDIOGRAPHY", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 14, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iFile, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const headers = ["CPT Code", "Description", "RVU", "Common Diagnoses", "Notes"];
    const rows = [
      ["99202–99205", "New Patient Office Visit (E/M)", "0.93–3.17", "I10, I25.10, I48.0", "Document MDM or time"],
      ["99212–99215", "Established Patient Office Visit", "0.70–2.11", "I50.9, I25.10, I10", "Level based on complexity"],
      ["99231–99233", "Hospital Subsequent Visit", "0.76–2.00", "I50.9, I21.9", "Inpatient daily rounding"],
      ["99221–99223", "Initial Hospital Admission E/M", "1.92–3.86", "I21.9, I48.91, I50.9", "Admission H&P required"],
      ["93000",       "Routine ECG with Interpretation", "0.17",     "I10, I25.10, R00.1", "Global; most common"],
      ["93005/93010", "ECG – Tracing/Interpretation only", "0.10/0.09", "R00.0, I48.0",   "Split billing scenarios"],
      ["93306",       "TTE – Complete with Doppler",     "1.51",     "I50.9, I34.0, I25.10", "Most common echo code"],
      ["93307",       "TTE – Complete without Doppler",  "1.28",     "I25.10, Q21.0",    "Pediatric/structural"],
      ["93308",       "TTE – Follow-up/Limited",         "0.94",     "I50.9, I34.0",     "Serial monitoring"],
      ["93312/93315", "TEE – w/ or w/o Doppler",         "2.38/1.96","I38, I34.0, I25.10","Hospital/ASC setting"],
      ["93320/93325", "Doppler Echo – complete/limited", "0.41/0.28", "I34.0, I35.0",    "Add-on to 93306–93308"],
    ];

    const colW = [1.0, 2.6, 0.5, 2.2, 2.1];
    const colX = [0.3, 1.35, 3.98, 4.52, 6.77];
    const colColors = [C.blue, C.navy, C.teal, C.navy, C.navy];

    // Header
    headers.forEach((h, i) => {
      s.addShape(pres.shapes.RECTANGLE, { x: colX[i], y: 0.78, w: colW[i], h: 0.42,
        fill: { color: colColors[i] } });
      s.addText(h, { x: colX[i], y: 0.78, w: colW[i], h: 0.42, fontSize: 9.5, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
    });

    rows.forEach((row, ri) => {
      const y = 1.22 + ri * 0.38;
      const bg = ri % 2 === 0 ? C.white : C.lightGray;
      colX.forEach((cx, ci) => {
        s.addShape(pres.shapes.RECTANGLE, { x: cx, y, w: colW[ci], h: 0.36, fill: { color: bg } });
        const isCode = ci === 0;
        s.addText(row[ci], { x: cx + 0.03, y, w: colW[ci] - 0.06, h: 0.36, fontSize: 9, color: isCode ? C.blue : C.darkGray, bold: isCode, align: "center", valign: "middle", fontFace: "Calibri" });
      });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 8 – CPT CODES – STRESS TESTS, CATH, NUCLEAR
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("KEY CPT CODES – STRESS TESTING, NUCLEAR & CARDIAC CATHETERIZATION", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 13, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iHeart, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const headers = ["CPT Code", "Description", "RVU", "Diagnoses", "Notes"];
    const rows = [
      ["93015",       "Cardiovascular Stress Test – complete", "0.97", "I25.10, R07.9", "Global – physician + tech"],
      ["93016",       "Stress Test – Physician supervision",   "0.54", "I25.10, I10",   "Pro component only"],
      ["93017",       "Stress Test – Tracing only (tech)",     "0.34", "I25.10",         "TC component"],
      ["93018",       "Stress Test – Interpretation",          "0.20", "R07.9, I25.10",  "26 modifier on global"],
      ["93350/93351", "Stress Echo (SE) – w/Doppler",          "1.54/2.23","I25.10, I50.9","Bundle 93306 with SE"],
      ["78451",       "Nuclear Stress – SPECT MPI multiple",   "1.54", "I25.10, R07.9",  "PA commonly required"],
      ["78452",       "Nuclear Stress – SPECT MPI single",     "1.18", "I25.10",         "Rest or stress only"],
      ["93454",       "Cardiac Cath – coronary angiography",   "8.55", "I25.10, I25.110","Cath lab; PA required"],
      ["93458",       "Left heart cath w/ coronary angio",     "9.10", "I25.10, I21.9",  "Most common cath code"],
      ["92920/92928", "PCI – single vessel / w stent",         "18.0/23.0","I25.110",    "Interventional only"],
      ["92941",       "PCI – acute MI",                        "26.5", "I21.9, I21.01",  "Emergency; no PA"],
    ];

    const colW = [1.0, 2.6, 0.5, 2.0, 2.3];
    const colX = [0.3, 1.35, 3.98, 4.52, 6.55];
    const colColors = [C.teal, C.navy, C.green, C.navy, C.navy];

    headers.forEach((h, i) => {
      s.addShape(pres.shapes.RECTANGLE, { x: colX[i], y: 0.78, w: colW[i], h: 0.42,
        fill: { color: colColors[i] } });
      s.addText(h, { x: colX[i], y: 0.78, w: colW[i], h: 0.42, fontSize: 9.5, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
    });

    rows.forEach((row, ri) => {
      const y = 1.22 + ri * 0.38;
      const bg = ri % 2 === 0 ? C.white : C.lightGray;
      colX.forEach((cx, ci) => {
        s.addShape(pres.shapes.RECTANGLE, { x: cx, y, w: colW[ci], h: 0.36, fill: { color: bg } });
        const isCode = ci === 0;
        s.addText(row[ci], { x: cx + 0.03, y, w: colW[ci] - 0.06, h: 0.36, fontSize: 9, color: isCode ? C.teal : C.darkGray, bold: isCode, align: "center", valign: "middle", fontFace: "Calibri" });
      });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 9 – CPT CODES – EP, MONITORING, VASCULAR
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("KEY CPT CODES – MONITORING, ELECTROPHYSIOLOGY & VASCULAR STUDIES", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 13, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iChart, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const headers = ["CPT Code", "Description", "RVU", "Diagnoses", "Notes"];
    const rows = [
      ["93224–93227", "Holter Monitor 24h (record/analysis)", "0.54–1.01","I48.0, R00.1","Technical or global"];,
      ["93241–93248", "Extended Holter (>48h–30 days)",      "0.62–1.25","I49.0, I48.0","Loop recorder setup"],
      ["93260/93261", "ILR Implant / Removal",               "4.5/1.2",  "I49.9, R55",  "Implantable loop recorder"],
      ["93280–93283", "Pacemaker Device Programming",        "0.41–0.61","I44.2, I49.5","Remote or in-person"],
      ["93289",       "ICD Device Interrogation – remote",   "0.45",     "I47.2, I49.01","Remote monitoring"],
      ["93620/93621", "EP Study – comprehensive",            "12.5/13.0","I47.1, I49.0","Hospital/cath lab"],
      ["93650/93653", "Ablation – AV node/SVT/AFib",         "14.0/22.0","I48.0, I47.1", "Complex ablation"],
      ["93923",       "Duplex Scan – extremity veins",       "1.22",     "I83.9, I87.2", "Vascular lab"],
      ["93971",       "Duplex Scan – unilateral extremity",  "0.90",     "I73.9, I80.3", "DVT workup"],
      ["93880/93882", "Carotid Duplex – bilateral/uni",      "1.34/0.88","I65.2, G45.9", "Cerebrovascular"],
      ["33361–33366", "TAVR – various access routes",        "60.0–80.0","I35.0, I35.9", "Complex structural"],
    ];

    const colW = [1.05, 2.5, 0.55, 2.0, 2.3];
    const colX = [0.3, 1.38, 3.91, 4.5, 6.52];
    const colColors = [C.red, C.navy, C.gold, C.navy, C.navy];

    headers.forEach((h, i) => {
      s.addShape(pres.shapes.RECTANGLE, { x: colX[i], y: 0.78, w: colW[i], h: 0.42,
        fill: { color: colColors[i] } });
      s.addText(h, { x: colX[i], y: 0.78, w: colW[i], h: 0.42, fontSize: 9.5, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
    });

    rows.forEach((row, ri) => {
      const y = 1.22 + ri * 0.38;
      const bg = ri % 2 === 0 ? C.white : C.lightGray;
      colX.forEach((cx, ci) => {
        s.addShape(pres.shapes.RECTANGLE, { x: cx, y, w: colW[ci], h: 0.36, fill: { color: bg } });
        const isCode = ci === 0;
        s.addText(row[ci], { x: cx + 0.03, y, w: colW[ci] - 0.06, h: 0.36, fontSize: 9, color: isCode ? C.red : C.darkGray, bold: isCode, align: "center", valign: "middle", fontFace: "Calibri" });
      });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 10 – COMMON PROCEDURES & CLINICAL CONTEXT
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.teal } });
    s.addText("COMMON PROCEDURES – CLINICAL CONTEXT & BILLING NOTES", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iUser, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const procs = [
      {
        name: "Echocardiography (TTE/TEE)",
        cpt: "93306, 93307, 93308, 93312",
        dx: "I50.9 – CHF, I34.0 – MR, I35.0 – AS",
        notes: "Document indication clearly. Separate billing for Doppler (93320/93325). TEE requires anesthesia or sedation documentation.",
        col: C.blue,
      },
      {
        name: "Cardiac Catheterization",
        cpt: "93454–93461",
        dx: "I25.10 – CAD, I25.110 – w/angina",
        notes: "Always requires PA. Bundle rules: don't bill 93563–93568 separately when included. Document coronary vessels interrogated.",
        col: C.teal,
      },
      {
        name: "Nuclear Stress Testing",
        cpt: "78451–78454 + 93015–93018",
        dx: "I25.10 – CAD, R07.9 – Chest Pain",
        notes: "PA required by most commercial payers. Bill nuclear (78451) and exercise stress (93015) separately. Document patient's ability to exercise vs pharmacological.",
        col: C.red,
      },
      {
        name: "Electrophysiology Study / Ablation",
        cpt: "93620–93657",
        dx: "I48.0 – AFib, I47.1 – SVT, I49.01 – VFib",
        notes: "Hospital / cath lab only. Complex bundling rules. Ablation codes include mapping; don't double-bill mapping codes separately without confirming payer policy.",
        col: C.navy,
      },
    ];

    procs.forEach((p, i) => {
      const col = i < 2 ? i : i - 2;
      const row = i < 2 ? 0 : 1;
      const x = 0.3 + col * 4.85;
      const y = 0.88 + row * 2.35;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 4.6, h: 2.2,
        fill: { color: "132B4E" }, rectRadius: 0.12 });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 0.52,
        fill: { color: p.col } });
      s.addText(p.name, { x: x + 0.12, y, w: 4.35, h: 0.52, fontSize: 12, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
      s.addText("CPT:", { x: x + 0.12, y: y + 0.6, w: 0.4, h: 0.28, fontSize: 9, bold: true, color: C.gold, fontFace: "Calibri" });
      s.addText(p.cpt, { x: x + 0.52, y: y + 0.6, w: 3.95, h: 0.28, fontSize: 9, color: C.offWhite, fontFace: "Calibri" });
      s.addText("ICD-10:", { x: x + 0.12, y: y + 0.92, w: 0.6, h: 0.28, fontSize: 9, bold: true, color: C.gold, fontFace: "Calibri" });
      s.addText(p.dx, { x: x + 0.74, y: y + 0.92, w: 3.73, h: 0.28, fontSize: 9, color: C.offWhite, fontFace: "Calibri" });
      s.addText(p.notes, { x: x + 0.12, y: y + 1.24, w: 4.35, h: 0.88, fontSize: 9, color: C.midGray, fontFace: "Calibri", lineSpacingMultiple: 1.3, valign: "top" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 11 – PLACE OF SERVICE (POS) SETTINGS
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("PLACE OF SERVICE (POS) – CODES, IMPACT & CARDIOLOGY USE", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iHospital, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const posData = [
      ["11", "Office",                    C.blue,  "Cardiology office/clinic visits\nE/M codes: 99202–99215\nECG (93000), Holter setup"],
      ["21", "Inpatient Hospital",        C.navy,  "Admission, daily rounding\n99221–99223, 99231–99233\nCardiac cath (93454–93461)"],
      ["22", "Outpatient Hospital",       C.teal,  "Hospital-based echo lab\nStress tests, Holter monitor\nVascular duplex studies"],
      ["23", "Emergency Room",            C.red,   "Emergency cardiac evaluation\n99283–99285 (E/M)\nEmergency PCI (92941)"],
      ["24", "ASC",                       "6A5ACD","Ablation procedures\nStructural interventions\nInvasive diagnostics"],
      ["02", "Telehealth (Office-based)", "007B7B","Virtual cardiology consult\n99202–99215 with GT modifier\nRemote device monitoring"],
    ];

    posData.forEach((p, i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      const x = 0.3 + col * 3.2;
      const y = 0.88 + row * 2.28;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.0, h: 2.1,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.1, y: y + 0.1, w: 0.52, h: 0.52,
        fill: { color: p[2] }, rectRadius: 0.08 });
      s.addText(`POS\n${p[0]}`, { x: x + 0.1, y: y + 0.1, w: 0.52, h: 0.52, fontSize: 9, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(p[1], { x: x + 0.7, y: y + 0.15, w: 2.2, h: 0.45, fontSize: 12, bold: true, color: p[2], valign: "middle", fontFace: "Calibri" });
      s.addText(p[3], { x: x + 0.15, y: y + 0.72, w: 2.75, h: 1.3, fontSize: 9.5, color: C.darkGray, fontFace: "Calibri", lineSpacingMultiple: 1.4, valign: "top" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 12 – BILLING BEST PRACTICES & MODIFIERS
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("BILLING BEST PRACTICES & KEY MODIFIERS IN CARDIOLOGY", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iClipboard, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    // Modifiers table
    s.addText("COMMON MODIFIERS", { x: 0.3, y: 0.85, w: 4.4, h: 0.38, fontSize: 12, bold: true, color: C.navy, fontFace: "Calibri", valign: "middle" });
    const modData = [
      ["-25", "Significant, separately identifiable E/M on same day as procedure"],
      ["-26", "Professional component only (interpretation)"],
      ["-TC", "Technical component only"],
      ["-59", "Distinct procedural service"],
      ["-76", "Repeat procedure by same physician"],
      ["-LT/-RT", "Left / Right side (laterality)"],
      ["-52", "Reduced services"],
      ["-57", "Decision for major surgery on same day"],
      ["-GT", "Via interactive audio/video (Telehealth)"],
    ];
    const mhdr = ["Modifier", "Description"];
    [0.3, 1.05].forEach((cx, ci) => {
      s.addShape(pres.shapes.RECTANGLE, { x: cx, y: 1.25, w: ci === 0 ? 0.75 : 3.65, h: 0.38, fill: { color: C.blue } });
      s.addText(mhdr[ci], { x: cx, y: 1.25, w: ci === 0 ? 0.75 : 3.65, h: 0.38, fontSize: 10, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
    });
    modData.forEach((m, ri) => {
      const y = 1.65 + ri * 0.36;
      const bg = ri % 2 === 0 ? C.white : C.lightGray;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y, w: 0.75, h: 0.34, fill: { color: bg } });
      s.addShape(pres.shapes.RECTANGLE, { x: 1.05, y, w: 3.65, h: 0.34, fill: { color: bg } });
      s.addText(m[0], { x: 0.3, y, w: 0.75, h: 0.34, fontSize: 10, bold: true, color: C.blue, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(m[1], { x: 1.1, y, w: 3.58, h: 0.34, fontSize: 9, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });

    // Right: Best Practices
    s.addText("BILLING BEST PRACTICES", { x: 5.1, y: 0.85, w: 4.6, h: 0.38, fontSize: 12, bold: true, color: C.navy, fontFace: "Calibri", valign: "middle" });
    const bps = [
      { icon: iCheck, txt: "Always link CPT to appropriate ICD-10 diagnosis code for medical necessity" },
      { icon: iCheck, txt: "Use -25 modifier when billing E/M on same day as echo or ECG" },
      { icon: iCheck, txt: "Verify global vs split billing for technical/professional components" },
      { icon: iCheck, txt: "Confirm bundling rules (NCCI edits) before billing multiple procedures same day" },
      { icon: iCheck, txt: "Document time or MDM for E/M level selection under 2021 guidelines" },
      { icon: iCheck, txt: "Submit claims within timely filing deadlines (typically 90–365 days)" },
      { icon: iCheck, txt: "Attach operative/procedure notes for high-value cardiac procedures" },
      { icon: iCheck, txt: "Track modifier -76/-77 for repeat procedures within same episode" },
      { icon: iCheck, txt: "Ensure correct rendering and billing NPI on all claims" },
    ];
    bps.forEach((b, i) => {
      const y = 1.25 + i * 0.46;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y, w: 4.6, h: 0.4,
        fill: { color: i % 2 === 0 ? C.white : C.lightGray }, rectRadius: 0.05 });
      s.addImage({ data: b.icon, x: 5.18, y: y + 0.08, w: 0.22, h: 0.22 });
      s.addText(b.txt, { x: 5.44, y, w: 4.2, h: 0.4, fontSize: 9, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 13 – AR MANAGEMENT
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("ACCOUNTS RECEIVABLE (AR) MANAGEMENT – CARDIOLOGY", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iDollar, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    // AR Aging buckets
    const buckets = [
      { label: "0–30 Days",   pct: 45, col: C.green },
      { label: "31–60 Days",  pct: 25, col: C.gold  },
      { label: "61–90 Days",  pct: 15, col: "F57C00" },
      { label: "91–120 Days", pct: 10, col: C.red   },
      { label: ">120 Days",   pct: 5,  col: "880E4F" },
    ];

    s.addText("AR AGING TARGETS", { x: 0.3, y: 0.85, w: 4.4, h: 0.38, fontSize: 12, bold: true, color: C.navy, fontFace: "Calibri" });
    buckets.forEach((b, i) => {
      const y = 1.3 + i * 0.65;
      const barW = (b.pct / 50) * 3.8;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.3, y, w: 0.95, h: 0.48,
        fill: { color: b.col }, rectRadius: 0.06 });
      s.addText(b.label, { x: 0.3, y, w: 0.95, h: 0.48, fontSize: 9, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.3, y: y + 0.1, w: barW, h: 0.28,
        fill: { color: b.col, transparency: 30 }, rectRadius: 0.05 });
      s.addText(`${b.pct}% of AR`, { x: 1.3 + barW + 0.1, y, w: 1.0, h: 0.48, fontSize: 9, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });

    // AR Working Workflow
    s.addText("AR WORKING PROCESS", { x: 5.1, y: 0.85, w: 4.6, h: 0.38, fontSize: 12, bold: true, color: C.navy, fontFace: "Calibri" });
    const steps = [
      ["Daily",     "Post payments, identify zero-pays, confirm ERA/EOB receipt"],
      ["Weekly",    "Work denials queue; call payers on 31–60 day unpaid claims"],
      ["Monthly",   "Review aging report by payer; identify trends"],
      ["Quarterly", "Analyze denial root causes; update billing protocols"],
      ["Ongoing",   "Appeal denied claims within payer timely limit (30–180 days)"],
    ];
    steps.forEach((st, i) => {
      const y = 1.3 + i * 0.65;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y, w: 4.6, h: 0.55,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.08 });
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.1, y, w: 0.78, h: 0.55,
        fill: { color: C.blue }, rectRadius: 0.08 });
      s.addText(st[0], { x: 5.1, y, w: 0.78, h: 0.55, fontSize: 9, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(st[1], { x: 5.94, y, w: 3.65, h: 0.55, fontSize: 9.5, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });

    // KPIs
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.3, y: 4.55, w: 9.4, h: 0.85,
      fill: { color: C.navy }, rectRadius: 0.1 });
    s.addText("KEY AR KPIs TO MONITOR:", { x: 0.5, y: 4.57, w: 2.0, h: 0.4, fontSize: 10, bold: true, color: C.gold, fontFace: "Calibri" });
    const kpis = ["Days in AR < 40", "Clean Claim Rate > 95%", "Denial Rate < 5%", "First Pass Resolution > 90%", "Collection Rate > 98%"];
    kpis.forEach((k, i) => {
      s.addText(`✓ ${k}`, { x: 0.4 + i * 1.88, y: 4.97, w: 1.75, h: 0.35, fontSize: 9, color: C.white, fontFace: "Calibri", align: "center" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 14 – DENIAL MANAGEMENT & APPEALS
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("DENIAL MANAGEMENT & APPEALS – TOP CARDIOLOGY DENIALS", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 15, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iExclaim, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const denials = [
      { reason: "No Prior Authorization",       pct: 28, fix: "Obtain retroactive PA; submit clinical notes. Prevent by verifying PA before DOS." },
      { reason: "Medical Necessity",             pct: 22, fix: "Submit detailed clinical documentation, LVEF, indication letter from provider." },
      { reason: "Duplicate Claim",               pct: 12, fix: "Review payer records for prior EOB. Resubmit with corrected claim or provide void/rebill." },
      { reason: "Bundling / NCCI Edit",          pct: 10, fix: "Review NCCI edits; append -59/-XU modifier if services are truly distinct." },
      { reason: "Non-Covered Service",           pct: 9,  fix: "Verify patient benefits. Issue ABN if appropriate. Patient responsibility." },
      { reason: "Timely Filing",                 pct: 8,  fix: "Appeal with proof of timely filing (EDI acknowledgement / prior claim submission). " },
      { reason: "Incorrect Modifier",            pct: 7,  fix: "Correct modifier; resubmit or appeal with documentation supporting separate service." },
      { reason: "Credentialing / NPI Issue",     pct: 4,  fix: "Verify provider is credentialed with payer. Update enrollment if needed." },
    ];

    // Header
    ["Denial Reason", "% of Denials", "Resolution Action"].forEach((h, ci) => {
      const cx = ci === 0 ? 0.3 : ci === 1 ? 3.2 : 4.15;
      const ww = ci === 0 ? 2.85 : ci === 1 ? 0.9 : 5.55;
      s.addShape(pres.shapes.RECTANGLE, { x: cx, y: 0.82, w: ww, h: 0.38, fill: { color: C.navy } });
      s.addText(h, { x: cx, y: 0.82, w: ww, h: 0.38, fontSize: 10, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
    });

    denials.forEach((d, i) => {
      const y = 1.22 + i * 0.52;
      const bg = i % 2 === 0 ? C.white : C.lightGray;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.3, y, w: 2.85, h: 0.48, fill: { color: bg } });
      s.addShape(pres.shapes.RECTANGLE, { x: 3.2, y, w: 0.9,  h: 0.48, fill: { color: bg } });
      s.addShape(pres.shapes.RECTANGLE, { x: 4.15, y, w: 5.55, h: 0.48, fill: { color: bg } });
      s.addText(d.reason, { x: 0.35, y, w: 2.75, h: 0.48, fontSize: 9.5, bold: true, color: C.navy, valign: "middle", fontFace: "Calibri" });
      // pct bar
      const barW = (d.pct / 30) * 0.75;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 3.25, y: y + 0.15, w: barW, h: 0.18, fill: { color: C.red }, rectRadius: 0.03 });
      s.addText(`${d.pct}%`, { x: 3.25 + barW + 0.03, y, w: 0.5, h: 0.48, fontSize: 9, bold: true, color: C.red, valign: "middle", fontFace: "Calibri" });
      s.addText(d.fix, { x: 4.2, y, w: 5.45, h: 0.48, fontSize: 8.5, color: C.darkGray, valign: "middle", fontFace: "Calibri" });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 15 – COMPLIANCE & DOCUMENTATION
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.navy } });
    s.addText("COMPLIANCE & DOCUMENTATION REQUIREMENTS", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 16, bold: true, color: C.white, valign: "middle", fontFace: "Calibri" });
    s.addImage({ data: iShield, x: 9.0, y: 0.12, w: 0.5, h: 0.5 });

    const compTopics = [
      {
        title: "E/M Documentation (2021 Guidelines)",
        items: [
          "Use Medical Decision Making (MDM) OR total physician time",
          "Document complexity: straightforward / low / moderate / high",
          "No more requirement to document History & Physical exam elements",
        ],
        col: C.blue,
      },
      {
        title: "Cardiac Procedure Notes",
        items: [
          "Operative/procedure note required for all interventional codes",
          "Document indication, technique, findings, and complications",
          "Image storage and interpretation reports for echo/nuclear",
        ],
        col: C.teal,
      },
      {
        title: "HIPAA & Data Security",
        items: [
          "PHI must be protected in all billing communications",
          "EHR access logs, encrypted transmissions required",
          "Business Associate Agreements (BAA) with vendors",
        ],
        col: C.red,
      },
      {
        title: "Medicare LCD/NCD Policies",
        items: [
          "Echocardiography: LCD L33598 – document clinical indication",
          "Nuclear Cardiology: NCD 220.12 – angina, pre-op eval",
          "Cardiac Cath: NCD 20.3 – medical necessity documentation",
        ],
        col: C.navy,
      },
      {
        title: "OIG High-Risk Areas in Cardiology",
        items: [
          "Upcoding E/M visits without adequate documentation",
          "Unbundling cardiac cath codes",
          "Echo with Doppler – billing separately when bundled",
        ],
        col: "7B1FA2",
      },
      {
        title: "Timely Filing Deadlines",
        items: [
          "Medicare: 1 year from DOS",
          "Medicaid: varies by state (90–365 days)",
          "Commercial: 90–180 days (check each payer contract)",
        ],
        col: C.gold,
      },
    ];

    compTopics.forEach((ct, i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      const x = 0.28 + col * 3.22;
      const y = 0.88 + row * 2.3;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.05, h: 2.15,
        fill: { color: C.white }, shadow: makeShadow(), rectRadius: 0.1 });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.05, h: 0.52,
        fill: { color: ct.col } });
      s.addText(ct.title, { x: x + 0.08, y, w: 2.9, h: 0.52, fontSize: 10, bold: true, color: C.white, valign: "middle", fontFace: "Calibri", lineSpacingMultiple: 1.15 });
      ct.items.forEach((item, j) => {
        const iy = y + 0.6 + j * 0.5;
        s.addShape(pres.shapes.OVAL, { x: x + 0.15, y: iy + 0.12, w: 0.1, h: 0.1, fill: { color: ct.col } });
        s.addText(item, { x: x + 0.3, y: iy, w: 2.65, h: 0.45, fontSize: 9, color: C.darkGray, fontFace: "Calibri", valign: "middle", lineSpacingMultiple: 1.2 });
      });
    });
  }

  // ═══════════════════════════════════════════════════════════
  // SLIDE 16 – Q&A / NEXT STEPS (Closing)
  // ═══════════════════════════════════════════════════════════
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.75, fill: { color: C.blue } });
    s.addText("Q&A  |  NEXT STEPS", { x: 0.4, y: 0, w: 9.2, h: 0.75, fontSize: 22, bold: true, color: C.white, valign: "middle", fontFace: "Calibri", charSpacing: 5 });

    s.addImage({ data: await iconB64(icons.FaHeartbeat, "#1E88E5", 512), x: 7.2, y: 0.9, w: 2.5, h: 2.5 });

    s.addText("We're Here to Help Your Practice Thrive", {
      x: 0.5, y: 0.9, w: 6.5, h: 0.7,
      fontSize: 22, bold: true, color: C.white, fontFace: "Calibri"
    });

    const nextSteps = [
      "Share your current billing workflow & pain points",
      "Provide payer mix breakdown for tailored solutions",
      "Review current denial categories for targeted improvement",
      "Discuss credentialing & enrollment status",
      "Agree on onboarding timeline & implementation plan",
    ];

    s.addText("NEXT STEPS FOR OUR PARTNERSHIP:", {
      x: 0.5, y: 1.7, w: 6.5, h: 0.4,
      fontSize: 12, bold: true, color: C.gold, fontFace: "Calibri"
    });

    nextSteps.forEach((ns, i) => {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 2.15 + i * 0.55, w: 5.8, h: 0.46,
        fill: { color: "132B4E" }, rectRadius: 0.07 });
      s.addShape(pres.shapes.OVAL, { x: 0.58, y: 2.22 + i * 0.55, w: 0.3, h: 0.3,
        fill: { color: C.lightBlue } });
      s.addText(`${i + 1}`, { x: 0.58, y: 2.22 + i * 0.55, w: 0.3, h: 0.3, fontSize: 9, bold: true, color: C.white, align: "center", valign: "middle", fontFace: "Calibri" });
      s.addText(ns, { x: 0.95, y: 2.15 + i * 0.55, w: 5.25, h: 0.46, fontSize: 10.5, color: C.offWhite, fontFace: "Calibri", valign: "middle" });
    });

    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.5, y: 5.0, w: 9.0, h: 0.45,
      fill: { color: C.blue, transparency: 60 }, rectRadius: 0.08 });
    s.addText("Thank you for your time · Questions & Discussion Welcome · Confidential & Proprietary", {
      x: 0.5, y: 5.0, w: 9.0, h: 0.45,
      fontSize: 10, color: C.midGray, align: "center", valign: "middle", fontFace: "Calibri"
    });
  }

  await pres.writeFile({ fileName: "/home/claude/Cardiology_Medical_Billing_Presentation.pptx" });
  console.log("Done!");
}

build().catch(console.error);
