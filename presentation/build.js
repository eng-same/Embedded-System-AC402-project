const pptxgen = require('pptxgenjs');
const React = require('react'); const RDS = require('react-dom/server'); const sharp = require('sharp');
const fa = require('react-icons/fa');
const { applyTheme } = require('/root/.claude/skills/synced/04b64ddb-bd51-4c3e-adc6-61bf9ab77c79_123466d8-822a-4907-a84e-ef98c3b3866e/pptx/scripts/apply_theme.js');
const THEME = { name: "Digital Health", headFontFace: "Cambria", bodyFontFace: "Calibri",
  colors: { dk1:"1B2A33", lt1:"FFFFFF", dk2:"0B3C49", lt2:"EAF4F4", accent1:"0E8C8C", accent2:"F2545B",
    accent3:"3BB3A6", accent4:"F7B32B", accent5:"5C6B73", accent6:"1D6FA3", hlink:"0E8C8C", folHlink:"5C6B73" } };
async function icon(Comp, color) {
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: '#'+color, size: 256 }));
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString('base64');
}
(async () => {
  const pres = new pptxgen(); pres.layout = 'LAYOUT_WIDE';
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Wearables and Medical Devices: Embedded Systems in Digital Healthcare";
  const C = pres.SchemeColor;
  pres.defineSlideMaster({ title: "TITLE", background: { color: THEME.colors.dk2 }, objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 11.7, h: 1.9, fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left" }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.3, w: 11.7, h: 1.2, fontSize: 18, color: C.background2 }, text: "" } } ] });
  pres.defineSlideMaster({ title: "CONTENT", background: { color: THEME.colors.lt1 },
    slideNumber: { x: 12.3, y: 6.95, w: 0.6, h: 0.35, fontSize: 10, color: THEME.colors.accent5 }, objects: [
    { text: { text: "AC402 Embedded Systems · Topic 12", options: { x: 0.6, y: 6.95, w: 6, h: 0.35, fontSize: 10, color: C.accent5 } } },
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.9, fontSize: 34, bold: true, color: C.text2, valign: "middle" }, text: "" } } ] });
  const T = (s, t) => s.addText(t, { placeholder: "title" });
  const content = (t) => { const s = pres.addSlide({ masterName: "CONTENT" }); T(s, t); return s; };
  const circ = async (s, Comp, x, y, d, bg, fg) => {
    s.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color: bg }, line: { type: "none" } });
    s.addImage({ data: await icon(Comp, fg), x: x + d*0.25, y: y + d*0.25, w: d*0.5, h: d*0.5 });
  };
  const H = THEME.colors;

  // 1 Title
  let s = pres.addSlide({ masterName: "TITLE" });
  s.addText("Wearables and Medical Devices", { placeholder: "title" });
  s.addText("Embedded Systems in Digital Healthcare\nAC402 Embedded Systems — Student Presentation", { placeholder: "body" });
  await circ(s, fa.FaHeartbeat, 0.8, 0.8, 1.1, H.accent2, H.lt1);
  s.addNotes("Introduce yourselves and the topic. Presenter 1 covers slides 1–5, Presenter 2 covers slides 6–10.");

  // 2 Agenda
  s = content("Agenda");
  const ag = [["What & why", fa.FaQuestionCircle], ["Anatomy of a device", fa.FaMicrochip], ["Sensors", fa.FaWaveSquare],
    ["Real devices", fa.FaClinicMedical], ["Challenges", fa.FaBatteryHalf], ["Safety & security", fa.FaShieldAlt], ["Future", fa.FaRocket]];
  for (let i = 0; i < ag.length; i++) {
    const x = 0.6 + i * 1.75;
    await circ(s, ag[i][1], x + 0.35, 2.4, 1.0, i % 2 ? H.accent1 : H.dk2, H.lt1);
    s.addText(`${i+1}`, { x, y: 1.7, w: 1.7, h: 0.5, align: "center", fontSize: 20, bold: true, color: C.accent2, isTextBox: true });
    s.addText(ag[i][0], { x, y: 3.6, w: 1.7, h: 0.9, align: "center", fontSize: 16, color: C.text1, isTextBox: true });
  }
  s.addNotes("Quick roadmap — about 2 minutes per section.");

  // 3 Why
  s = content("Healthcare is moving from the clinic to the body");
  s.addText([
    { text: "Digital healthcare", options: { bold: true, breakLine: true } },
    { text: "Uses connected devices and software to monitor, diagnose and treat patients continuously — not only during a hospital visit.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "Embedded systems make it possible", options: { bold: true, breakLine: true } },
    { text: "A tiny, low-power computer inside each device reads sensors, processes signals in real time and communicates results securely." } ],
    { x: 0.6, y: 1.6, w: 6.2, h: 4.5, fontSize: 18, color: C.text1, valign: "top", paraSpaceAfter: 6, isTextBox: true });
  const stats = [["24/7", "continuous monitoring"], ["< 1 mW", "average power in many wearables"], ["Years", "battery life of implants such as pacemakers"]];
  stats.forEach(([n, l], i) => {
    const y = 1.6 + i * 1.6;
    s.addShape(pres.ShapeType.roundRect, { x: 7.4, y, w: 5.3, h: 1.35, rectRadius: 0.15, fill: { color: H.lt2 }, line: { type: "none" } });
    s.addText(n, { x: 7.6, y, w: 2.2, h: 1.35, fontSize: 34, bold: true, color: C.accent1, valign: "middle", isTextBox: true });
    s.addText(l, { x: 9.8, y, w: 2.8, h: 1.35, fontSize: 16, color: C.text1, valign: "middle", isTextBox: true });
  });
  s.addNotes("Explain the shift from episodic care to continuous, remote monitoring, enabled by embedded hardware.");

  // 4 Anatomy
  s = content("Anatomy of a medical wearable");
  const blocks = [["Sensors", "PPG, ECG, IMU, temperature", fa.FaWaveSquare], ["Analog front-end", "Amplify, filter, ADC", fa.FaSlidersH],
    ["MCU / SoC", "ARM Cortex-M, DSP, TinyML", fa.FaMicrochip], ["Wireless", "Bluetooth LE, NFC", fa.FaBluetoothB], ["Phone & cloud", "App, doctor dashboard", fa.FaCloud]];
  for (let i = 0; i < blocks.length; i++) {
    const x = 0.6 + i * 2.5;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.9, w: 2.1, h: 2.9, rectRadius: 0.15, fill: { color: i === 2 ? H.dk2 : H.lt2 }, line: { type: "none" } });
    await circ(s, blocks[i][2], x + 0.55, 2.1, 1.0, i === 2 ? H.accent2 : H.accent1, H.lt1);
    s.addText(blocks[i][0], { x: x + 0.1, y: 3.2, w: 1.9, h: 0.6, align: "center", fontSize: 17, bold: true, color: i === 2 ? C.background1 : C.text2, isTextBox: true });
    s.addText(blocks[i][1], { x: x + 0.1, y: 3.8, w: 1.9, h: 0.9, align: "center", fontSize: 14, color: i === 2 ? C.background2 : C.text1, isTextBox: true });
    if (i < 4) s.addShape(pres.ShapeType.rightArrow, { x: x + 2.15, y: 3.15, w: 0.3, h: 0.4, fill: { color: H.accent5 }, line: { type: "none" } });
  }
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 5.3, w: 12.1, h: 1.1, rectRadius: 0.15, fill: { color: H.lt2 }, line: { type: "none" } });
  s.addText([{ text: "Power: ", options: { bold: true, color: H.accent2 } }, { text: "Li-ion / coin cell + power-management IC; the MCU sleeps most of the time and wakes only to sample and send data." }],
    { x: 0.9, y: 5.3, w: 11.6, h: 1.1, fontSize: 16, color: C.text1, valign: "middle", isTextBox: true });
  s.addNotes("Walk the signal chain left to right. Emphasise that the MCU is the heart of the system.");

  // 5 Sensors
  s = content("Key sensors and what they measure");
  const sens = [["PPG (optical)", "Heart rate, SpO₂, HRV using green/red/IR LEDs", fa.FaHeartbeat], ["ECG electrodes", "Heart rhythm, detection of atrial fibrillation", fa.FaChartLine],
    ["IMU (accel + gyro)", "Steps, sleep, fall detection", fa.FaRunning], ["Temperature", "Skin temperature, fever and cycle tracking", fa.FaThermometerHalf],
    ["Electrochemical", "Glucose in CGMs, sweat analysis", fa.FaTint], ["Pressure / flow", "Blood pressure, insulin pump occlusion", fa.FaTachometerAlt]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.6 + Math.floor(i / 3) * 2.55;
    s.addShape(pres.ShapeType.roundRect, { x, y, w: 3.85, h: 2.3, rectRadius: 0.15, fill: { color: H.lt2 }, line: { type: "none" } });
    await circ(s, sens[i][2], x + 0.25, y + 0.3, 0.9, H.accent1, H.lt1);
    s.addText(sens[i][0], { x: x + 1.3, y: y + 0.3, w: 2.45, h: 0.9, fontSize: 18, bold: true, color: C.text2, valign: "middle", isTextBox: true });
    s.addText(sens[i][1], { x: x + 0.25, y: y + 1.3, w: 3.4, h: 0.9, fontSize: 15, color: C.text1, valign: "top", isTextBox: true });
  }
  s.addNotes("Mention sensor fusion: combining PPG with IMU data removes motion artefacts.");

  // 6 Devices
  s = content("Embedded systems in real medical devices");
  const dev = [["Smartwatch", "ECG app, irregular rhythm alerts, SpO₂", "Consumer wearable", fa.FaClock],
    ["CGM", "Glucose reading every few minutes, sent to phone over BLE", "Wearable medical", fa.FaTint],
    ["Insulin pump", "Closed-loop with CGM: an \"artificial pancreas\"", "Wearable medical", fa.FaSyringe],
    ["Pacemaker", "Senses rhythm and paces the heart; runs for years", "Implantable", fa.FaHeart]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.08;
    s.addShape(pres.ShapeType.roundRect, { x, y: 1.6, w: 2.8, h: 4.9, rectRadius: 0.15, fill: { color: i % 2 ? H.lt2 : H.dk2 }, line: { type: "none" } });
    await circ(s, dev[i][3], x + 0.85, 1.9, 1.1, H.accent2, H.lt1);
    const dark = i % 2 === 0;
    s.addText(dev[i][0], { x: x + 0.2, y: 3.15, w: 2.4, h: 0.6, align: "center", fontSize: 20, bold: true, color: dark ? C.background1 : C.text2, isTextBox: true });
    s.addText(dev[i][2], { x: x + 0.2, y: 3.75, w: 2.4, h: 0.4, align: "center", fontSize: 13, italic: true, color: dark ? C.accent3 : C.accent1, isTextBox: true });
    s.addText(dev[i][1], { x: x + 0.25, y: 4.3, w: 2.3, h: 2.0, fontSize: 15, color: dark ? C.background2 : C.text1, valign: "top", isTextBox: true });
  }
  s.addNotes("Presenter 2 starts here. Move from consumer to life-critical devices — requirements get stricter.");

  // 7 Challenges
  s = content("Design challenges for medical embedded systems");
  const ch = [["Ultra-low power", "Sleep modes, duty cycling, energy harvesting", fa.FaBatteryHalf],
    ["Size & comfort", "Tiny PCBs, flexible electronics, biocompatible cases", fa.FaCompressArrowsAlt],
    ["Real-time & reliability", "Deterministic response (RTOS), fail-safe modes", fa.FaStopwatch],
    ["Signal accuracy", "Motion noise, skin tone, calibration, clinical validation", fa.FaBullseye]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.6 + Math.floor(i / 2) * 2.55;
    await circ(s, ch[i][2], x, y + 0.3, 1.2, i % 2 ? H.accent1 : H.accent2, H.lt1);
    s.addText(ch[i][0], { x: x + 1.45, y: y + 0.2, w: 4.4, h: 0.6, fontSize: 20, bold: true, color: C.text2, isTextBox: true });
    s.addText(ch[i][1], { x: x + 1.45, y: y + 0.8, w: 4.4, h: 1.0, fontSize: 16, color: C.text1, valign: "top", isTextBox: true });
  }
  s.addNotes("Trade-offs: more sampling = better accuracy but shorter battery life.");

  // 8 Security & regulation
  s = content("Safety, security and regulation");
  s.addShape(pres.ShapeType.roundRect, { x: 0.6, y: 1.6, w: 5.9, h: 4.9, rectRadius: 0.15, fill: { color: H.dk2 }, line: { type: "none" } });
  await circ(s, fa.FaLock, 0.9, 1.85, 0.9, H.accent2, H.lt1);
  s.addText("Cybersecurity", { x: 2.0, y: 1.85, w: 4.3, h: 0.9, fontSize: 22, bold: true, color: C.background1, valign: "middle", isTextBox: true });
  s.addText([{ text: "Secure boot and signed firmware", options: { bullet: true, breakLine: true } },
    { text: "Encrypted BLE pairing and data (AES)", options: { bullet: true, breakLine: true } },
    { text: "Secure OTA updates", options: { bullet: true, breakLine: true } },
    { text: "Protect patient privacy (HIPAA / GDPR)", options: { bullet: true } }],
    { x: 0.9, y: 3.0, w: 5.4, h: 3.2, fontSize: 17, color: C.background2, paraSpaceAfter: 8, valign: "top", isTextBox: true });
  s.addShape(pres.ShapeType.roundRect, { x: 6.8, y: 1.6, w: 5.9, h: 4.9, rectRadius: 0.15, fill: { color: H.lt2 }, line: { type: "none" } });
  await circ(s, fa.FaBalanceScale, 7.1, 1.85, 0.9, H.accent1, H.lt1);
  s.addText("Standards", { x: 8.2, y: 1.85, w: 4.3, h: 0.9, fontSize: 22, bold: true, color: C.text2, valign: "middle", isTextBox: true });
  s.addText([{ text: "IEC 62304 — medical device software lifecycle", options: { bullet: true, breakLine: true } },
    { text: "ISO 14971 — risk management", options: { bullet: true, breakLine: true } },
    { text: "IEC 60601 — electrical safety", options: { bullet: true, breakLine: true } },
    { text: "FDA / CE approval before market", options: { bullet: true } }],
    { x: 7.1, y: 3.0, w: 5.4, h: 3.2, fontSize: 17, color: C.text1, paraSpaceAfter: 8, valign: "top", isTextBox: true });
  s.addNotes("A hacked insulin pump or pacemaker is a safety issue, not just a data issue.");

  // 9 Future
  s = content("What comes next");
  const fut = [["TinyML on-device", "AI runs on the MCU — instant alerts, less data sent"], ["Smart patches", "Thin, flexible, disposable sensors worn for days"],
    ["Remote patient monitoring", "Doctors follow chronic patients from home"], ["Non-invasive sensing", "Glucose and blood pressure without needles or cuffs"]];
  s.addShape(pres.ShapeType.line, { x: 0.9, y: 3.0, w: 11.5, h: 0, line: { color: H.accent1, width: 3 } });
  fut.forEach(([t, d], i) => {
    const x = 0.6 + i * 3.1;
    s.addShape(pres.ShapeType.ellipse, { x: x + 1.15, y: 2.7, w: 0.6, h: 0.6, fill: { color: i % 2 ? H.accent1 : H.accent2 }, line: { color: H.lt1, width: 3 } });
    s.addText(t, { x, y: 3.6, w: 2.9, h: 0.8, align: "center", fontSize: 18, bold: true, color: C.text2, isTextBox: true });
    s.addText(d, { x, y: 4.4, w: 2.9, h: 1.4, align: "center", fontSize: 15, color: C.text1, valign: "top", isTextBox: true });
  });
  s.addNotes("Trends driven by better MCUs, lower power and edge AI.");

  // 10 Conclusion
  s = pres.addSlide({ masterName: "TITLE" });
  s.addText("Small computers, life-changing impact", { placeholder: "title" });
  s.addText("Embedded systems turn sensors into continuous, personal and secure healthcare.\nThank you — Questions?", { placeholder: "body" });
  await circ(s, fa.FaStethoscope, 0.8, 0.8, 1.1, H.accent1, H.lt1);
  s.addNotes("Summarise: sensing → processing → connectivity → security. Invite questions.");

  await pres.writeFile({ fileName: "Wearables_Medical_Devices.pptx" });
  await applyTheme("Wearables_Medical_Devices.pptx", THEME);
})();
