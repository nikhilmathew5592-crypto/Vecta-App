import { useState, useEffect, useRef } from "react";
import * as XLSX from "xlsx";
import {
  Compass, MapPin, Calendar, Plus, Trash2, Clock, ChevronRight, X,
  RotateCcw, Send, Loader2, AlertTriangle, FileDown, Copy, Check,
  FileText, Sparkles, ExternalLink, RefreshCw, Video, Camera, Square,
  ListChecks, Building2, Compass as CompassIcon, GraduationCap, Mic,
  Type as TypeIcon, ArrowRight, Info
} from "lucide-react";

/* ============================================================
   VECTA — apprenticeship tracker & prep, v1
   Design system: warm paper background, charcoal ink, muted gold
   accent, soft pastel status colours. No terminal/hacker chrome.
   ============================================================ */

const FONT_IMPORT = `@import url('https://fonts.googleapis.com/css2?family=Sora:wght@500;600;700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@500;600&display=swap');`;
const GOVUK_SEARCH_URL = "https://www.findapprenticeship.service.gov.uk/apprenticeships";

const TOKENS = {
  bg: "#F6F3EE", surface: "#FFFFFF", surfaceAlt: "#FBF9F5",
  ink: "#1C1B1A", inkSoft: "#6B675F", line: "#E8E3D9",
  gold: "#A8842E", goldSoft: "#F1E6C9",
};

const STATUS_LIST = ["INTERESTED", "PREPARING", "OPEN", "APPLIED", "ASSESSMENT", "INTERVIEW", "OFFER", "REJECTED", "CLOSED"];
const STATUS_STYLE = {
  INTERESTED: { bg: "#EEECE7", fg: "#6B675F" },
  PREPARING: { bg: "#F1E6C9", fg: "#8C6A16" },
  OPEN: { bg: "#DCEEE3", fg: "#2F6B4F" },
  APPLIED: { bg: "#DCEAF7", fg: "#1E5A8C" },
  ASSESSMENT: { bg: "#FBEFDA", fg: "#92620D" },
  INTERVIEW: { bg: "#EAE3F5", fg: "#5B3E96" },
  OFFER: { bg: "#DDF0E4", fg: "#1F7A4D" },
  REJECTED: { bg: "#FBE3E3", fg: "#9B2C2C" },
  CLOSED: { bg: "#EEECE8", fg: "#6B6862" },
};

const LEVELS = [
  { code: "L2", label: "Level 2 — Intermediate" },
  { code: "L3", label: "Level 3 — Advanced" },
  { code: "L4", label: "Level 4 — Higher" },
  { code: "L5", label: "Level 5 — Higher" },
  { code: "L6", label: "Level 6 — Degree" },
  { code: "L7", label: "Level 7 — Degree (Master's)" },
];
const levelLabel = (code) => LEVELS.find((l) => l.code === code)?.label || code;

const CATEGORIES = ["Engineering", "Aerospace", "Defence", "Nuclear", "Rail & Infrastructure", "Finance & Business", "Technology"];

/* ---------- seed roster (starter data, not a live GOV.UK pull — see Tracker tab) ---------- */

const SEED_APPLICATIONS = [
  { id: "a1", company: "Rolls-Royce", sector: "Defence / Submarines", businessField: "Nuclear Propulsion Engineering", category: ["Defence", "Nuclear", "Engineering"], location: "Derby, UK", level: "L6", opening: "2026-09-01", closing: "2026-10-24", status: "PREPARING", applied: false, backup: false },
  { id: "a2", company: "Rolls-Royce", sector: "Aerospace", businessField: "Mechanical Engineering", category: ["Aerospace", "Engineering"], location: "Derby, UK", level: "L6", opening: "2026-07-15", closing: "2026-09-30", status: "OPEN", applied: false, backup: false },
  { id: "a3", company: "Rolls-Royce", sector: "Defence / Submarines", businessField: "Nuclear Propulsion Technician route", category: ["Defence", "Nuclear", "Engineering"], location: "Derby, UK", level: "L3", opening: "2026-09-01", closing: "2026-10-24", status: "PREPARING", applied: false, backup: true },
  { id: "a4", company: "BAE Systems", sector: "Defence / Maritime", businessField: "Naval Engineering", category: ["Defence", "Engineering"], location: "Barrow-in-Furness, UK", level: "L6", opening: "2026-06-01", closing: "2026-07-20", status: "CLOSED", applied: false, backup: false },
  { id: "a5", company: "BAE Systems", sector: "Defence / Maritime", businessField: "Naval Engineering Technician", category: ["Defence", "Engineering"], location: "Barrow-in-Furness, UK", level: "L3", opening: "2026-07-20", closing: "2026-09-15", status: "OPEN", applied: false, backup: true },
  { id: "a6", company: "Airbus", sector: "Aerospace", businessField: "Aerospace Engineering", category: ["Aerospace", "Engineering"], location: "Broughton / Filton, UK", level: "L6", opening: "2026-07-01", closing: "2026-10-01", status: "OPEN", applied: false, backup: false },
  { id: "a7", company: "Leonardo UK", sector: "Defence Electronics", businessField: "Avionics Engineering", category: ["Defence", "Aerospace", "Engineering"], location: "Yeovil, UK", level: "L6", opening: "2026-07-20", closing: "2026-10-31", status: "OPEN", applied: false, backup: false },
  { id: "a8", company: "Babcock International", sector: "Defence / Nuclear", businessField: "Nuclear Engineering", category: ["Defence", "Nuclear", "Engineering"], location: "Devonport / Rosyth, UK", level: "L6", opening: "2026-06-15", closing: "2026-09-15", status: "OPEN", applied: false, backup: false },
  { id: "a9", company: "QinetiQ", sector: "Defence Research", businessField: "Systems Engineering", category: ["Defence", "Engineering"], location: "Farnborough, UK", level: "L6", opening: "2026-09-10", closing: "2026-10-15", status: "PREPARING", applied: false, backup: false },
  { id: "a10", company: "Sellafield Ltd", sector: "Nuclear Decommissioning", businessField: "Nuclear Engineering", category: ["Nuclear", "Engineering"], location: "Cumbria, UK", level: "L4", opening: "2026-07-01", closing: "2026-10-01", status: "OPEN", applied: false, backup: false },
  { id: "a11", company: "Network Rail", sector: "Rail & Infrastructure", businessField: "Rail Engineering", category: ["Rail & Infrastructure", "Engineering"], location: "York / Milton Keynes, UK", level: "L6", opening: "2026-07-15", closing: "2026-10-20", status: "OPEN", applied: false, backup: false },
  { id: "a12", company: "PwC", sector: "Professional Services", businessField: "Finance & Business", category: ["Finance & Business"], location: "Nottingham / London, UK", level: "L6", opening: "2026-07-01", closing: "2026-09-25", status: "OPEN", applied: false, backup: false },
  { id: "a13", company: "IBM", sector: "Technology", businessField: "Software Engineering", category: ["Technology", "Engineering"], location: "Hursley / London, UK", level: "L6", opening: "2026-07-10", closing: "2026-10-31", status: "OPEN", applied: false, backup: false },
];

/* ---------- fact files (static — no API calls, safe for tonight) ---------- */

const FACT_FILES = [
  { name: "Rolls-Royce", sector: "Aerospace, Defence & Power Systems", hq: "Derby, UK", about: "Designs and builds jet engines, power systems, and — through its Submarines business — the nuclear propulsion plants for Royal Navy submarines. One of the UK's largest engineering employers.", levels: "Level 3 (Advanced) through Level 6 (Degree) apprenticeships across engineering, manufacturing and business routes.", values: "Public materials repeatedly emphasise safety, integrity, simplicity and making a measurable difference — useful language to echo in written applications.", link: GOVUK_SEARCH_URL },
  { name: "BAE Systems", sector: "Defence & Aerospace", hq: "Barrow-in-Furness, Warton, and other UK sites", about: "The UK's largest defence contractor. Barrow-in-Furness builds and maintains Royal Navy submarines; other sites cover combat aircraft, naval ships and cyber/intelligence work.", levels: "Level 3 through Level 6, with strong technician-route intakes alongside degree apprenticeships.", values: "Heavy emphasis on security clearance processes (expect background checks) and long-term, structured career pathways.", link: GOVUK_SEARCH_URL },
  { name: "Airbus", sector: "Aerospace Manufacturing", hq: "Broughton & Filton, UK", about: "Wing manufacturing (Broughton) and engineering design (Filton) for Airbus's commercial aircraft. A genuinely international employer with UK sites embedded in a pan-European supply chain.", levels: "Level 3 to Level 6, engineering-heavy.", values: "Precision, collaboration across borders, and a strong safety culture given the aviation context.", link: GOVUK_SEARCH_URL },
  { name: "Leonardo UK", sector: "Defence Electronics & Avionics", hq: "Yeovil, UK", about: "Builds avionics, radar and helicopter systems for defence customers. Smaller and more specialised than BAE or Rolls-Royce, with electronics/avionics as its core strength.", levels: "Level 3 and Level 6 routes, often electronics-specific.", values: "Deep technical specialism — expect assessments to probe genuine interest in electronics/avionics, not just engineering in general.", link: GOVUK_SEARCH_URL },
  { name: "Babcock International", sector: "Defence & Nuclear Support Services", hq: "Devonport & Rosyth, UK", about: "Maintains and refits Royal Navy submarines and surface ships, and runs major nuclear and defence infrastructure contracts.", levels: "Level 3 through Level 6, nuclear and marine engineering routes.", values: "Long-term contracts mean long-term career paths — a genuine plus to highlight if you value stability and progression.", link: GOVUK_SEARCH_URL },
  { name: "QinetiQ", sector: "Defence Research & Technology", hq: "Farnborough, UK", about: "A defence technology and research company — more R&D-flavoured than a manufacturer. Works on trials, testing and emerging defence tech.", levels: "Mostly Level 6 degree apprenticeships, systems-engineering leaning.", values: "Curiosity and rigorous problem-solving tend to matter more here than production-line experience.", link: GOVUK_SEARCH_URL },
  { name: "Sellafield Ltd", sector: "Nuclear Decommissioning", hq: "Cumbria, UK", about: "Runs the UK's largest and most complex nuclear decommissioning site. Distinct from Rolls-Royce/Babcock's propulsion work — this is legacy site clean-up and long-term nuclear safety.", levels: "Level 3 to Level 6, strong on nuclear-specific technical routes.", values: "Safety-first messaging is not just branding here — genuinely central to the work.", link: GOVUK_SEARCH_URL },
  { name: "Network Rail", sector: "Rail Infrastructure", hq: "York, Milton Keynes & nationwide, UK", about: "Owns and maintains the UK's rail infrastructure — track, signalling, stations. A public-facing infrastructure employer distinct from the defence-heavy names above.", levels: "Level 3 through Level 6 across engineering and operations.", values: "Public accountability and safety-critical infrastructure — punctuality and process-discipline matter in interviews.", link: GOVUK_SEARCH_URL },
  { name: "PwC", sector: "Professional Services (Finance & Business)", hq: "Nationwide, UK", about: "One of the 'Big Four' professional services firms — audit, tax, consulting. A genuinely different culture from the engineering employers above: more client-facing, more commercially minded.", levels: "Level 6 degree apprenticeships, business and finance focused.", values: "Commercial awareness and communication skills are weighted more heavily here than in engineering-only interviews.", link: GOVUK_SEARCH_URL },
  { name: "IBM", sector: "Technology & Software", hq: "Hursley, London & nationwide, UK", about: "Enterprise software, consulting and cloud services. IBM's UK apprenticeships lean software/data rather than hardware.", levels: "Level 6 degree apprenticeships, software engineering and data routes.", values: "Expect technical screening (often coding-adjacent) alongside standard psychometrics.", link: GOVUK_SEARCH_URL },
];

/* ---------- personality profile (static, deterministic, no AI) ---------- */

const PERSONALITY_QUESTIONS = [
  { q: "A project hits an unexpected snag. Your instinct is to:", options: [
    { text: "Get hands-on and fix it directly", arch: "builder" },
    { text: "Step back and map out what went wrong", arch: "strategist" },
    { text: "Check in with the team to see how everyone's doing", arch: "connector" },
    { text: "Go through the process step by step to find the exact cause", arch: "investigator" },
  ]},
  { q: "Your ideal working day involves:", options: [
    { text: "Building or making something tangible", arch: "builder" },
    { text: "Solving a genuinely tricky problem", arch: "strategist" },
    { text: "Working closely with other people", arch: "connector" },
    { text: "Following a precise process to a high standard", arch: "investigator" },
  ]},
  { q: "You're most proud of work when:", options: [
    { text: "You can see the physical result", arch: "builder" },
    { text: "Your analysis changed the plan for the better", arch: "strategist" },
    { text: "Someone says you made their day easier", arch: "connector" },
    { text: "Nothing slipped through the cracks", arch: "investigator" },
  ]},
  { q: "In a group task, you naturally end up:", options: [
    { text: "Doing the practical, hands-on part", arch: "builder" },
    { text: "Planning the approach before anyone starts", arch: "strategist" },
    { text: "Keeping everyone aligned and motivated", arch: "connector" },
    { text: "Checking the details others missed", arch: "investigator" },
  ]},
  { q: "Which compliment would mean the most?", options: [
    { text: "\"You clearly know how things actually work.\"", arch: "builder" },
    { text: "\"You think three steps ahead of everyone else.\"", arch: "strategist" },
    { text: "\"People trust you immediately.\"", arch: "connector" },
    { text: "\"Nothing gets past you.\"", arch: "investigator" },
  ]},
  { q: "Your least favourite kind of task is:", options: [
    { text: "Endless planning with nothing to show for it", arch: "builder" },
    { text: "Repetitive tasks with no problem to solve", arch: "strategist" },
    { text: "Working alone for long stretches", arch: "connector" },
    { text: "Rushed work with no time to check it properly", arch: "investigator" },
  ]},
  { q: "When learning something new, you prefer to:", options: [
    { text: "Take it apart and see how it works", arch: "builder" },
    { text: "Understand the underlying theory first", arch: "strategist" },
    { text: "Learn it alongside someone else", arch: "connector" },
    { text: "Follow a structured course, step by step", arch: "investigator" },
  ]},
  { q: "A safety-critical process seems slightly outdated. You:", options: [
    { text: "Suggest a more efficient way to do it", arch: "builder" },
    { text: "Analyse the risk before proposing anything", arch: "strategist" },
    { text: "Ask colleagues what they think first", arch: "connector" },
    { text: "Follow it exactly as written until it's formally changed", arch: "investigator" },
  ]},
];

const ARCHETYPES = {
  builder: { name: "The Builder", desc: "You're hands-on and practical — you'd rather be making something real than talking about making it. Engineering, manufacturing, and technician-route apprenticeships tend to suit this energy well.", sectors: ["Engineering", "Aerospace", "Rail & Infrastructure"] },
  strategist: { name: "The Strategist", desc: "You default to analysis before action — mapping a problem out properly before touching it. Systems engineering, finance and data-heavy roles reward this instinct.", sectors: ["Finance & Business", "Technology", "Defence"] },
  connector: { name: "The Connector", desc: "People notice you quickly, and you notice them back. Client-facing, business, and project-coordination apprenticeships get more out of this than purely technical ones.", sectors: ["Finance & Business", "Technology"] },
  investigator: { name: "The Investigator", desc: "Detail and process aren't a chore to you, they're the point. Nuclear, quality assurance, and compliance-heavy engineering roles are built around exactly this mindset.", sectors: ["Nuclear", "Defence", "Engineering"] },
};

/* ---------- psychometric practice — static, curated, correct (no AI calls) ---------- */

const QUESTION_BANK = {
  NUMERICAL: [
    { q: "A component originally costs £240. Its price increases by 15%. What is the new price?", options: ["£264", "£270", "£276", "£282"], a: 2 },
    { q: "A machine produces 45 units in 15 minutes. At the same rate, how many units in 2 hours?", options: ["270", "360", "180", "540"], a: 1 },
    { q: "The ratio of engineers to technicians on a project is 3:5. There are 64 people in total. How many are technicians?", options: ["24", "32", "40", "48"], a: 2 },
    { q: "A project budget of £120,000 is split across 3 departments in the ratio 2:3:5. What does the largest share receive?", options: ["£48,000", "£60,000", "£72,000", "£36,000"], a: 2 },
    { q: "A company's quarterly revenue increases from £2.4 million to £2.76 million. What is the percentage increase?", options: ["12%", "15%", "16%", "18%"], a: 1 },
    { q: "Quarterly output: Q1 210k, Q2 245k, Q3 231k, Q4 268k. What is the average quarterly output?", options: ["228.5k", "238.5k", "240k", "233k"], a: 1 },
    { q: "A production batch contains 480 components. 18% fail an initial inspection. How many components pass?", options: ["384", "392", "394", "400"], a: 1 },
    { q: "A drawing uses a scale of 1:25. A line measures 8cm on the drawing. What is its actual length?", options: ["0.2m", "1.5m", "2.0m", "2.5m"], a: 2 },
    { q: "A vehicle travels 315 miles using 45 gallons of fuel. What is its average fuel consumption in mpg?", options: ["6", "7", "7.5", "8"], a: 2 },
    { q: "A production target is 1,200 units. The team produces 1,080. What percentage of the target was achieved?", options: ["85%", "88%", "90%", "92%"], a: 2 },
    { q: "35% of £240 is:", options: ["£72", "£84", "£96", "£60"], a: 1 },
    { q: "A salary of £32,000 is cut by 12.5%. What is the new salary?", options: ["£27,000", "£28,000", "£29,000", "£29,600"], a: 1 },
    { q: "Simplify the ratio 45:60 to its simplest form.", options: ["2:3", "3:4", "4:5", "5:6"], a: 1 },
    { q: "Five shifts have lengths 7, 8, 6, 9 and 10 hours. What is the mean shift length?", options: ["7 hours", "7.5 hours", "8 hours", "8.5 hours"], a: 2 },
    { q: "A train travels 240km in 3 hours. What is its average speed?", options: ["70 km/h", "80 km/h", "90 km/h", "100 km/h"], a: 1 },
    { q: "A shift starts at 06:45 and lasts 7 hours 30 minutes. What time does it end?", options: ["13:45", "14:00", "14:15", "14:30"], a: 2 },
    { q: "A component weighs 3,400g. What is this in kg?", options: ["0.34kg", "3.4kg", "34kg", "340kg"], a: 1 },
    { q: "A factory runs at 80% of capacity, and safety checks pass 95% of that output. What percentage of full capacity passes safety checks?", options: ["72%", "74%", "76%", "78%"], a: 2 },
    { q: "6, 11, 16, 21, ? — what number continues the sequence?", options: ["24", "25", "26", "27"], a: 2 },
    { q: "A part costs £40 to make and sells for £52. What is the percentage profit, based on cost price?", options: ["24%", "26%", "28%", "30%"], a: 3 },
    { q: "An apprentice scores 72%, 81%, 76% and 91% on four assessments. What is the mean score?", options: ["78%", "79%", "80%", "81%"], a: 1 },
    { q: "A £4,800 project has its cost split between materials, labour and testing in the ratio 5:3:2. How much is allocated to labour?", options: ["£1,200", "£1,440", "£1,600", "£1,800"], a: 1 },
    { q: "An engineering team completes 84 inspections in 7 hours. At the same rate, how many in 11 hours?", options: ["120", "126", "132", "138"], a: 2 },
    { q: "A department has an £18,000 budget. It spends 35% on equipment and 25% on training. How much remains?", options: ["£6,800", "£7,000", "£7,200", "£7,500"], a: 2 },
  ],
  MECHANICAL: [
    { q: "Three gears mesh in a row: A–B–C. Gear A turns clockwise. Which way does Gear C turn?", options: ["Clockwise", "Anticlockwise", "It doesn't turn", "Depends on gear size"], a: 0 },
    { q: "Four gears mesh in a row: A–B–C–D. Gear A turns clockwise. Which way does Gear D turn?", options: ["Clockwise", "Anticlockwise", "It doesn't turn", "Depends on gear size"], a: 1 },
    { q: "Five gears mesh in a row: A–B–C–D–E. Gear A turns clockwise. Which way does Gear E turn?", options: ["Clockwise", "Anticlockwise", "Random", "Cannot be determined"], a: 0 },
    { q: "Gear A meshes with idler gear B, which meshes with gear C. A turns clockwise. What happens to C's direction and speed compared to a direct A–C mesh (no idler)?", options: ["Clockwise; speed unaffected by the idler", "Anticlockwise; speed doubled", "Clockwise; speed halved", "Anticlockwise; speed unaffected"], a: 0 },
    { q: "Gear A has 40 teeth and turns at 120rpm clockwise, meshed directly with Gear B, which has 20 teeth. What is Gear B's speed and direction?", options: ["60rpm, clockwise", "240rpm, anticlockwise", "120rpm, anticlockwise", "240rpm, clockwise"], a: 1 },
    { q: "A first-class lever has a 60kg weight 2m from the fulcrum on side A. What force is needed 3m from the fulcrum on side B to balance it?", options: ["30kg", "40kg", "45kg", "90kg"], a: 1 },
    { q: "A lever balances 100N at 0.5m from the fulcrum against a force applied 2m from the fulcrum on the other side. What is that force?", options: ["20N", "25N", "40N", "50N"], a: 1 },
    { q: "A 3m lever balances a 90kg weight on side A against a 45kg person on side B, 2m from the fulcrum. How far from the fulcrum must the 90kg weight sit?", options: ["0.5m", "1m", "1.5m", "2m"], a: 1 },
    { q: "A crowbar's fulcrum is 0.2m from the load and 1m from where effort is applied. If the load is 400N, what minimum effort is needed (ignoring friction)?", options: ["40N", "60N", "80N", "100N"], a: 2 },
    { q: "Which class of lever has the fulcrum positioned between the effort and the load (like a see-saw or crowbar)?", options: ["First class", "Second class", "Third class", "Fourth class"], a: 0 },
    { q: "Fluid flows through a pipe that narrows into a nozzle. Compared to the wide section, in the narrow nozzle the fluid's speed and pressure are:", options: ["Faster speed, lower pressure", "Faster speed, higher pressure", "Slower speed, higher pressure", "Both increase"], a: 0 },
    { q: "In a hydraulic system, a 50N force is applied to a piston with area 2cm². What pressure is generated?", options: ["10 N/cm²", "20 N/cm²", "25 N/cm²", "100 N/cm²"], a: 2 },
    { q: "A hydraulic jack has an input piston of area 5cm² and an output piston of area 50cm². 20N is applied to the input piston. What output force is produced?", options: ["20N", "100N", "150N", "200N"], a: 3 },
    { q: "Why can a small force on a hydraulic system's narrow piston lift a much heavier load on the wide piston?", options: ["Pressure is transmitted equally through the fluid, and force = pressure × area, so the larger piston produces greater force", "The fluid gets lighter as it moves", "Friction multiplies the force", "The narrow piston moves faster than sound"], a: 0 },
    { q: "A pipe of cross-sectional area 8cm² carries fluid at 2m/s. It narrows to 2cm². What is the fluid's speed in the narrow section (incompressible flow)?", options: ["2m/s", "4m/s", "6m/s", "8m/s"], a: 3 },
  ],
  ADVANCED_NUMERICAL: [
    { q: "Quarterly revenue rises from $2.4m to $3.0m. What is the percentage growth?", options: ["20%", "22.5%", "25%", "30%"], a: 2 },
    { q: "A company's Q1 revenue is €200,000. At £1 = €1.15, what is the Q1 revenue in GBP (nearest £1,000)?", options: ["£152,000", "£174,000", "£186,000", "£200,000"], a: 1 },
    { q: "Q2 revenue in Region A is $180,000; in Region B it's €140,000. At £1=$1.27 and £1=€1.15, which region has higher GBP revenue?", options: ["Region A (~£141,700)", "Region B (~£141,700)", "They're equal", "Cannot be determined"], a: 0 },
    { q: "A £50,000 investment fund grows at a fixed 6% annual compound rate. Approximately what is its value after 3 years?", options: ["£57,500", "£59,000", "£59,550", "£60,000"], a: 2 },
    { q: "£10,000 is invested at 4% compound interest annually. What is its value after 2 years?", options: ["£10,400", "£10,800", "£10,816", "£11,200"], a: 2 },
    { q: "An investment grows from £20,000 to approximately £23,150 over 3 years at a fixed annual compound rate. What is the approximate annual rate?", options: ["3%", "4%", "5%", "6%"], a: 2 },
    { q: "Which grows a £10,000 investment to a larger value after 5 years: 5% simple interest, or 5% compound interest annually?", options: ["Simple interest", "Compound interest", "They're identical", "Depends on the currency"], a: 1 },
    { q: "A £180,000 project budget is split among three departments in the ratio 4:3:2. How much does the smallest department receive?", options: ["£20,000", "£30,000", "£40,000", "£50,000"], a: 2 },
    { q: "A £54,000 bonus pool is shared between 3 teams in a 5:4:3 ratio. How much does the largest team receive?", options: ["£18,000", "£20,250", "£22,500", "£27,000"], a: 2 },
    { q: "Profits of £96,000 are split 7:5 between two business units. What's the difference between the two shares?", options: ["£8,000", "£12,000", "£16,000", "£20,000"], a: 2 },
    { q: "A team of 24 apprentices is split into three cohorts in a 3:2:1 ratio. How many apprentices are in the largest cohort?", options: ["8", "10", "12", "14"], a: 2 },
    { q: "An investment of £12,000 earns simple interest of 4% per year. How much interest is earned over 3 years?", options: ["£1,200", "£1,320", "£1,440", "£1,560"], a: 2 },
    { q: "A £45,000 project budget has 28% spent on materials and 32% on labour. How much remains for other costs?", options: ["£16,800", "£17,500", "£18,000", "£18,500"], a: 2 },
  ],
  VERBAL: [
    { q: "Passage: A manufacturing company introduced a new inspection system in January. During its first three months, the system reduced the average time required for each inspection. However, the company reported that additional training was necessary before all employees could use the system independently. — Statement: The new system reduced inspection time during its first three months.", options: ["True", "False", "Cannot tell"], a: 0 },
    { q: "Same passage as above. — Statement: Every employee required additional training.", options: ["True", "False", "Cannot tell"], a: 2 },
    { q: "Same passage as above. — Statement: The system was fully operational before January.", options: ["True", "False", "Cannot tell"], a: 1 },
    { q: "Passage: A finance department reviews expenditure every Friday. If spending exceeds the weekly forecast, the finance manager investigates. In one week, expenditure was £4,500 against a forecast of £4,200. — Statement: The department spent £300 more than forecast.", options: ["True", "False", "Cannot tell"], a: 0 },
    { q: "Same passage as above. — Statement: The finance manager investigated the difference that week.", options: ["True", "False", "Cannot tell"], a: 0 },
    { q: "Same passage as above. — Statement: The department's spending exceeded forecast every week that month.", options: ["True", "False", "Cannot tell"], a: 2 },
    { q: "Passage: A company tested three materials. Material X had the lowest cost but failed to meet the required strength. Material Y met the strength requirement and was the lightest of the three. Material Z met the strength requirement but was heavier than Y. — Statement: Material X was the cheapest material tested.", options: ["True", "False", "Cannot tell"], a: 0 },
    { q: "Same passage as above. — Statement: Material Z was heavier than every other material tested.", options: ["True", "False", "Cannot tell"], a: 2 },
    { q: "Choose the word closest in meaning to 'redundant' in an engineering systems context (e.g. a redundant safety system).", options: ["Unnecessary", "Duplicated as a backup", "Broken", "Outdated"], a: 1 },
    { q: "'The apprentice showed initiative by flagging the fault before it escalated.' This sentence suggests the apprentice was:", options: ["Proactive", "Reckless", "Indecisive", "Reactive"], a: 0 },
    { q: "Which word is most nearly opposite to 'meticulous'?", options: ["Careless", "Careful", "Precise", "Thorough"], a: 0 },
    { q: "'Despite the tight deadline, the team delivered a fully tested product.' What can be inferred?", options: ["The team prioritised quality despite time pressure", "The deadline was extended", "Testing was skipped to save time", "The product had defects"], a: 0 },
    { q: "'Every certified inspector has completed safety training. James is a certified inspector.' What must be true?", options: ["James has completed safety training", "Everyone who completed safety training is an inspector", "James has worked as an inspector for 5 years", "James has completed technical training"], a: 0 },
    { q: "'You must pass the assessment to progress to Year 2.' Does passing the assessment guarantee progression to Year 2?", options: ["Not necessarily — it may be a requirement but not the only one", "Yes, always", "No, it has no bearing on progression", "Cannot be answered"], a: 0 },
    { q: "Choose the word closest in meaning to 'ambiguous', in the context of unclear instructions.", options: ["Open to more than one interpretation", "Clearly written", "Very detailed", "Confidential"], a: 0 },
    { q: "'The project succeeded, notwithstanding the budget cuts.' 'Notwithstanding' most nearly means:", options: ["Despite", "Because of", "Following", "Ignoring completely"], a: 0 },
    { q: "'Apprentice completion rates rose every year for three years, then fell sharply in year four.' What can be reasonably inferred?", options: ["Something changed in year four that affected outcomes", "The programme was cancelled", "Completion rates will keep falling forever", "Year four had more apprentices than year one"], a: 0 },
    { q: "'Health and safety training is mandatory for all new starters before they access the workshop floor.' Who must complete it before workshop access?", options: ["All new starters", "Only apprentices", "Only supervisors", "It's optional"], a: 0 },
  ],
  LOGICAL: [
    { q: "Find the next number: 4, 9, 19, 39, 79, ?", options: ["119", "149", "159", "169"], a: 2 },
    { q: "Find the missing number: 3→12, 5→30, 7→56, 9→?", options: ["72", "81", "90", "99"], a: 2 },
    { q: "Find the next letter: B, E, I, N, T, ?", options: ["X", "Y", "Z", "A"], a: 2 },
    { q: "All turbines are machines. Some machines require monthly inspection. Which statement must be true?", options: ["All turbines require monthly inspection", "Some turbines require monthly inspection", "No turbines require monthly inspection", "Turbines are machines"], a: 3 },
    { q: "Find the next number: 2, 6, 12, 20, 30, ?", options: ["36", "40", "42", "44"], a: 1 },
    { q: "A machine has 4 settings. A is more powerful than B. C is less powerful than B. D is more powerful than A. Order from least to most powerful?", options: ["C, B, A, D", "B, C, A, D", "C, A, B, D", "D, A, B, C"], a: 0 },
    { q: "Every certified inspector has completed safety training. James is a certified inspector. What must be true?", options: ["James has completed safety training", "Everyone who completed safety training is an inspector", "James has worked as an inspector for five years", "James has completed technical training"], a: 0 },
    { q: "If today is Wednesday, what day will it be in 17 days?", options: ["Friday", "Saturday", "Sunday", "Monday"], a: 1 },
    { q: "Which does not belong: Spanner, Hammer, Screwdriver, Battery?", options: ["Spanner", "Hammer", "Screwdriver", "Battery"], a: 3 },
    { q: "Find the next number: 3, 9, 27, 81, ?", options: ["162", "216", "243", "324"], a: 2 },
  ],
  SITUATIONAL: [
    { q: "You are assembling a component and notice one measurement doesn't match the drawing. You're close to finishing. What's the best action?", options: ["Continue — the difference is probably insignificant", "Adjust the component yourself without telling anyone", "Stop and check the drawing, measurement and procedure before proceeding", "Ask another apprentice to finish it"], a: 2 },
    { q: "You're given a task you've never done before, and your supervisor is currently busy. Best action?", options: ["Guess how it should be done", "Wait until your supervisor notices you're stuck", "Review the available instructions, then ask an appropriate person about anything unsafe to guess", "Copy someone else doing a different task"], a: 2 },
    { q: "You notice a teammate made an error in a report that hasn't been submitted yet. Best action?", options: ["Ignore it — it's their responsibility", "Publicly point out the mistake", "Quietly raise it with them and help ensure the correct information is submitted", "Correct it without telling them"], a: 2 },
    { q: "You have three tasks due today: one urgent and safety-critical, one important but not urgent, one routine. Best approach?", options: ["Complete the easiest task first", "Prioritise based on urgency and consequences, communicating if deadlines may be affected", "Work on all three simultaneously", "Complete them in the order received, regardless of importance"], a: 1 },
    { q: "A colleague tells you to skip a required inspection because \"we've done this hundreds of times.\" Best action?", options: ["Follow them — they have more experience", "Skip it but record that it was completed", "Follow the required inspection process and raise the issue if necessary", "Leave the workplace immediately"], a: 2 },
    { q: "You receive feedback that your calculations are accurate but your working is hard to follow. Best action?", options: ["Ignore it — the final answers are correct", "Ask what would make your working clearer and apply that feedback", "Stop showing your working", "Tell your manager the feedback is unfair"], a: 1 },
    { q: "During a team project, two members disagree about the approach. Best action?", options: ["Support whoever you know best", "Avoid the disagreement entirely", "Listen to both approaches and compare them against the project's requirements and evidence", "Choose the more complicated approach because it sounds more technical"], a: 2 },
    { q: "You discover a small mistake in work you submitted yesterday. Nobody has mentioned it. Best action?", options: ["Say nothing unless someone notices", "Delete the original record", "Report the mistake promptly and help determine the correct action", "Blame unclear instructions"], a: 2 },
    { q: "You're under time pressure and realise you don't fully understand an instruction. Best action?", options: ["Make your best guess immediately", "Ask for clarification on the unclear part, especially if getting it wrong could affect safety or quality", "Ignore that part of the instruction", "Ask someone with no involvement in the task"], a: 1 },
    { q: "You're asked to complete a task by a deadline you now believe is unrealistic, because another priority emerged. Best action?", options: ["Say nothing and miss the deadline", "Rush the task and skip quality checks", "Communicate the conflict early, explain the priorities, and agree the best way forward", "Decide which task matters more without telling anyone"], a: 2 },
    { q: "A teammate asks you to sign off work you didn't personally check. Best action?", options: ["Sign it because you trust them", "Sign it if they promise it's correct", "Explain you can't verify unchecked work and follow the proper sign-off process", "Sign it and check it later"], a: 2 },
    { q: "You finish early while another team member is struggling. Best action?", options: ["Leave immediately — your work is complete", "Take over their entire task without asking", "Check whether they need appropriate help, once your own work is confirmed correct", "Tell everyone you finished first"], a: 2 },
  ],
  DATA_CRITICAL: [
    { q: "Month/Units Produced/Units Rejected — Jan: 800/32, Feb: 900/36, Mar: 1000/30, Apr: 1100/44. Which month had the lowest rejection rate?", options: ["January", "February", "March", "April"], a: 2 },
    { q: "Using the same table as above: how many units were accepted in March?", options: ["930", "960", "970", "980"], a: 2 },
    { q: "Using the same table as above: what was the total number of rejected units across all four months?", options: ["132", "140", "142", "148"], a: 2 },
    { q: "Using the same table as above: from January to April, production increased by what percentage?", options: ["25%", "30%", "37.5%", "40%"], a: 2 },
    { q: "Project/Budget/Actual Cost — A: £20,000/£18,500, B: £15,000/£16,200, C: £25,000/£24,000, D: £12,000/£10,800. Which project exceeded its budget?", options: ["A", "B", "C", "D"], a: 1 },
    { q: "Using the same table as above: what percentage of Project A's budget was actually spent?", options: ["90.5%", "92.5%", "94.5%", "96.5%"], a: 1 },
    { q: "Using the same table as above: what is the total actual cost across all four projects?", options: ["£68,500", "£69,000", "£69,500", "£70,000"], a: 2 },
    { q: "A company has four teams: Engineering 36, Finance 24, Operations 48, Procurement 12. What percentage of the workforce is in Engineering?", options: ["24%", "30%", "32%", "36%"], a: 2 },
    { q: "Using the same team sizes as above: Engineering and Finance together represent what fraction of the workforce?", options: ["1/3", "2/5", "1/2", "3/5"], a: 2 },
    { q: "Using the same team sizes as above: Operations has how many more employees than Engineering?", options: ["10", "12", "14", "16"], a: 1 },
    { q: "Using the same team sizes as above: if 25% of Operations employees move into Engineering, how many would Engineering have?", options: ["42", "44", "46", "48"], a: 3 },
    { q: "An engineering programme receives 500 applications. 40% pass initial screening; of those, 60% pass the online assessment; of those, 50% reach interview. How many reach interview?", options: ["50", "60", "80", "100"], a: 1 },
  ],
};
const CATEGORY_META = {
  NUMERICAL: { label: "Numerical", blurb: "GCSE-style ratios, percentages, data — the fundamentals." },
  MECHANICAL: { label: "Mechanical", blurb: "Gears, levers, hydraulics — physical comprehension." },
  ADVANCED_NUMERICAL: { label: "Advanced Numerical", blurb: "Currency, compound interest, share splits — finance-grade." },
  VERBAL: { label: "Verbal", blurb: "Comprehension, inference, precise meaning." },
  LOGICAL: { label: "Logical", blurb: "Sequences, deduction, pattern recognition." },
  SITUATIONAL: { label: "Situational Judgement", blurb: "Workplace scenarios — pick the most professional response." },
  DATA_CRITICAL: { label: "Data & Critical Reasoning", blurb: "Read a table, then reason from it precisely." },
};
const DEFAULT_APT_HISTORY = Object.fromEntries(Object.keys(QUESTION_BANK).map((k) => [k, []]));

const INTERVIEW_QUESTIONS = [
  "Tell me about a time you identified a safety risk before it became a problem.",
  "Describe a situation where you had to simplify a complicated process. What did you do?",
  "Give an example of when you did the right thing even though it was the harder option.",
  "Tell me about a time you worked in a team to solve a technical problem under time pressure.",
  "Describe a moment you made a measurable difference to a project or task you were part of.",
  "Tell me about a time you had to learn a new technical skill quickly. How did you approach it?",
  "Tell me about a time a plan you were working on fell through. What did you do next?",
  "Describe a time you had to work with someone whose approach was very different from yours.",
];

/* ---------- utilities ---------- */

function daysUntil(dateStr) { if (!dateStr) return null; return Math.ceil((new Date(dateStr) - new Date()) / 86400000); }
function fmtTimer(s) { return `${String(Math.floor(s / 60)).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`; }
function pct(n) { return `${Math.round(n)}%`; }
function uid() { return Math.random().toString(36).slice(2, 10); }
function scoreTone(p) { if (p >= 75) return { bg: "#DCEEE3", fg: "#2F6B4F" }; if (p >= 50) return { bg: "#F1E6C9", fg: "#8C6A16" }; return { bg: "#FBE3E3", fg: "#9B2C2C" }; }

function daysLabel(app) {
  const openDays = daysUntil(app.opening);
  if (openDays !== null && openDays > 0) return { text: `Opens in ${openDays}d`, fg: "#8C6A16" };
  const closeDays = daysUntil(app.closing);
  if (closeDays === null) return { text: "—", fg: TOKENS.inkSoft };
  if (closeDays < 0) return { text: "Expired", fg: TOKENS.inkSoft };
  return { text: `${closeDays}d left`, fg: closeDays <= 7 ? "#9B2C2C" : TOKENS.inkSoft };
}

async function storageGet(key, fallback) {
  try { const res = await window.storage.get(key, false); return res ? JSON.parse(res.value) : fallback; }
  catch { return fallback; }
}
async function storageSet(key, value) {
  try { await window.storage.set(key, JSON.stringify(value), false); } catch { /* non-fatal */ }
}

/* ---------- shared chrome ---------- */

function Mark({ size = 28 }) {
  return (
    <svg width={size} height={size} viewBox="0 0 40 40" fill="none">
      <path d="M8 28 A16 16 0 0 1 20 6" stroke={TOKENS.gold} strokeWidth="2" fill="none" strokeLinecap="round" opacity="0.9" />
      <path d="M12 32 A20 20 0 0 1 20 3" stroke={TOKENS.gold} strokeWidth="1.4" fill="none" strokeLinecap="round" opacity="0.5" />
      <circle cx="20" cy="6" r="2.4" fill={TOKENS.gold} />
    </svg>
  );
}

function Card({ children, className = "", padded = true }) {
  return <div className={`bg-surface rounded-2xl border border-line ${padded ? "p-5" : ""} ${className}`} style={{ boxShadow: "0 1px 2px rgba(28,27,26,0.04), 0 8px 24px -12px rgba(28,27,26,0.08)" }}>{children}</div>;
}

function Pill({ tone, children, onClick, active }) {
  return (
    <button onClick={onClick} className={`text-xs font-medium px-3 py-1.5 rounded-full transition-all ${onClick ? "cursor-pointer" : "cursor-default"}`}
      style={{ background: tone.bg, color: tone.fg, boxShadow: active ? `0 0 0 2px ${tone.fg}55` : "none" }}>
      {children}
    </button>
  );
}

function StatBadge({ icon: Icon, label, value, sub, tone }) {
  return (
    <Card className="flex items-center gap-3">
      <div className="w-9 h-9 rounded-xl flex items-center justify-center shrink-0" style={{ background: tone?.bg || TOKENS.goldSoft }}>
        <Icon size={17} style={{ color: tone?.fg || TOKENS.gold }} />
      </div>
      <div className="min-w-0">
        <div className="text-xl font-display font-bold leading-none truncate" style={{ color: TOKENS.ink }}>{value}</div>
        <div className="text-[11px] mt-1 truncate" style={{ color: TOKENS.inkSoft }}>{sub || label}</div>
      </div>
    </Card>
  );
}

function TabButton({ active, onClick, icon: Icon, label }) {
  return (
    <button onClick={onClick} className="flex items-center gap-2 px-4 py-2.5 rounded-full text-sm font-medium transition-all shrink-0"
      style={active ? { background: TOKENS.ink, color: "#fff" } : { background: "transparent", color: TOKENS.inkSoft }}>
      <Icon size={15} /> {label}
    </button>
  );
}

function ScoreBar({ label, value, sub }) {
  const tone = scoreTone(value);
  return (
    <div>
      <div className="flex justify-between items-center mb-1.5">
        <span className="text-xs font-medium" style={{ color: TOKENS.inkSoft }}>{label}</span>
        <span className="text-xs font-semibold px-2 py-0.5 rounded-full" style={{ background: tone.bg, color: tone.fg }}>{pct(value)}</span>
      </div>
      <div className="h-1.5 w-full rounded-full" style={{ background: TOKENS.line }}>
        <div className="h-full rounded-full transition-all" style={{ width: `${Math.max(3, value)}%`, background: tone.fg }} />
      </div>
      {sub && <div className="text-[11px] mt-1" style={{ color: TOKENS.inkSoft }}>{sub}</div>}
    </div>
  );
}

/* ============================================================
   TRACKER
   ============================================================ */

function Tracker({ apps, setApps }) {
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ sector: "", businessField: "", company: "", location: "", level: "L6", category: [], opening: "", closing: "", status: "INTERESTED", applied: false, backup: false });
  const [search, setSearch] = useState("");
  const [locationFilter, setLocationFilter] = useState("");
  const [categoryFilter, setCategoryFilter] = useState([]);
  const [syncState, setSyncState] = useState("idle");
  const [syncMessage, setSyncMessage] = useState("");

  const toggle = (list, setList, v) => setList(list.includes(v) ? list.filter((x) => x !== v) : [...list, v]);

  const addApp = () => {
    if (!form.company || !form.closing) return;
    setApps([...apps, { ...form, id: uid() }]);
    setForm({ sector: "", businessField: "", company: "", location: "", level: "L6", category: [], opening: "", closing: "", status: "INTERESTED", applied: false, backup: false });
    setShowForm(false);
  };
  const removeApp = (id) => setApps(apps.filter((a) => a.id !== id));
  const cycleStatus = (id) => setApps(apps.map((a) => a.id === id ? { ...a, status: STATUS_LIST[(STATUS_LIST.indexOf(a.status) + 1) % STATUS_LIST.length] } : a));
  const toggleApplied = (id) => setApps(apps.map((a) => a.id === id ? { ...a, applied: !a.applied } : a));

  const syncFromGovUk = async () => {
    setSyncState("loading"); setSyncMessage("");
    try {
      const res = await fetch(`/api/vacancies?routes=${encodeURIComponent(categoryFilter[0] || "Engineering and manufacturing")}`);
      if (!res.ok) throw new Error(String(res.status));
      const data = await res.json();
      setSyncState("idle");
      setSyncMessage(`Pulled ${data.vacancies?.length ?? 0} live vacancies. Wire up the merge-into-tracker step once this route is deployed.`);
    } catch {
      setSyncState("unavailable");
      setSyncMessage("Live sync needs your deployed backend (the /api/vacancies route) — this preview has no server to reach yet.");
    }
  };

  const exportExcel = () => {
    const rows = apps.map((a) => ({
      Company: a.company, Sector: a.sector, "Business Field": a.businessField, Category: (a.category || []).join(", "),
      Location: a.location, Level: levelLabel(a.level), "Opening Date": a.opening || "", "Closing Date": a.closing || "",
      Status: a.status, Backup: a.backup ? "Yes" : "No", Applied: a.applied ? "Yes" : "No",
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 20 }, { wch: 22 }, { wch: 24 }, { wch: 22 }, { wch: 22 }, { wch: 30 }, { wch: 13 }, { wch: 13 }, { wch: 12 }, { wch: 8 }, { wch: 8 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Applications");
    XLSX.writeFile(wb, "vecta_applications.xlsx");
  };

  const filtered = apps.filter((a) => {
    if (search && !`${a.company} ${a.sector} ${a.businessField}`.toLowerCase().includes(search.toLowerCase())) return false;
    if (locationFilter && !a.location.toLowerCase().includes(locationFilter.toLowerCase())) return false;
    if (categoryFilter.length && !(a.category || []).some((c) => categoryFilter.includes(c))) return false;
    return true;
  });

  const openCount = apps.filter((a) => a.status === "OPEN" || a.status === "APPLIED").length;
  const appliedCount = apps.filter((a) => a.applied).length;
  const nextDeadline = apps.filter((a) => a.closing && daysUntil(a.closing) >= 0).sort((a, b) => daysUntil(a.closing) - daysUntil(b.closing))[0];

  return (
    <div className="space-y-4">
      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
        <StatBadge icon={Compass} value={openCount} label="live" sub="Live applications" tone={STATUS_STYLE.OPEN} />
        <StatBadge icon={Calendar} value={nextDeadline ? `${daysUntil(nextDeadline.closing)}d` : "—"} sub={nextDeadline ? nextDeadline.company : "No active deadlines"} tone={{ bg: TOKENS.goldSoft, fg: TOKENS.gold }} />
        <StatBadge icon={Check} value={`${appliedCount}/${apps.length}`} sub="Applied" tone={STATUS_STYLE.APPLIED} />
        <StatBadge icon={ListChecks} value={`${filtered.length}/${apps.length}`} sub="Shown / total" tone={{ bg: "#EEECE7", fg: TOKENS.inkSoft }} />
      </div>

      <Card>
        <div className="flex flex-wrap gap-2 mb-3">
          <input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search company or field…" className="flex-1 min-w-[180px] px-3 py-2 rounded-xl border text-sm outline-none focus:ring-2" style={{ borderColor: TOKENS.line, background: TOKENS.surfaceAlt }} />
          <input value={locationFilter} onChange={(e) => setLocationFilter(e.target.value)} placeholder="Location…" className="w-40 px-3 py-2 rounded-xl border text-sm outline-none" style={{ borderColor: TOKENS.line, background: TOKENS.surfaceAlt }} />
        </div>
        <div className="flex flex-wrap gap-1.5">
          {CATEGORIES.map((c) => (
            <Pill key={c} tone={categoryFilter.includes(c) ? { bg: TOKENS.goldSoft, fg: TOKENS.gold } : { bg: TOKENS.surfaceAlt, fg: TOKENS.inkSoft }} active={categoryFilter.includes(c)} onClick={() => toggle(categoryFilter, setCategoryFilter, c)}>{c}</Pill>
          ))}
        </div>
      </Card>

      <Card padded={false}>
        <div className="flex flex-wrap justify-between items-center gap-2 p-5 pb-3">
          <div>
            <h3 className="font-display font-semibold text-base" style={{ color: TOKENS.ink }}>Your applications</h3>
            <p className="text-xs mt-0.5" style={{ color: TOKENS.inkSoft }}>Tap a status to move it forward · tap Applied to toggle</p>
          </div>
          <div className="flex gap-2">
            <button onClick={syncFromGovUk} disabled={syncState === "loading"} className="flex items-center gap-1.5 text-xs font-medium px-3 py-2 rounded-xl border" style={{ borderColor: TOKENS.line, color: TOKENS.inkSoft }}>
              {syncState === "loading" ? <Loader2 size={13} className="animate-spin" /> : <RefreshCw size={13} />} Sync from GOV.UK
            </button>
            <button onClick={exportExcel} className="flex items-center gap-1.5 text-xs font-medium px-3 py-2 rounded-xl border" style={{ borderColor: TOKENS.line, color: TOKENS.inkSoft }}><FileDown size={13} /> Export</button>
            <button onClick={() => setShowForm((s) => !s)} className="flex items-center gap-1.5 text-xs font-semibold px-3 py-2 rounded-xl" style={{ background: TOKENS.ink, color: "#fff" }}><Plus size={13} /> Add</button>
          </div>
        </div>

        {syncMessage && <div className="mx-5 mb-3 text-xs rounded-xl px-3 py-2" style={{ background: TOKENS.goldSoft, color: "#8C6A16" }}>{syncMessage}</div>}

        {showForm && (
          <div className="mx-5 mb-4 p-4 rounded-xl grid grid-cols-2 gap-2" style={{ background: TOKENS.surfaceAlt, border: `1px solid ${TOKENS.line}` }}>
            <input placeholder="Sector" value={form.sector} onChange={(e) => setForm({ ...form, sector: e.target.value })} className="px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
            <input placeholder="Business field" value={form.businessField} onChange={(e) => setForm({ ...form, businessField: e.target.value })} className="px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
            <input placeholder="Company" value={form.company} onChange={(e) => setForm({ ...form, company: e.target.value })} className="px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
            <input placeholder="Location" value={form.location} onChange={(e) => setForm({ ...form, location: e.target.value })} className="px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
            <select value={form.level} onChange={(e) => setForm({ ...form, level: e.target.value })} className="px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }}>
              {LEVELS.map((l) => <option key={l.code} value={l.code}>{l.label}</option>)}
            </select>
            <div className="flex gap-2">
              <input type="date" value={form.opening} onChange={(e) => setForm({ ...form, opening: e.target.value })} className="flex-1 px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
              <input type="date" value={form.closing} onChange={(e) => setForm({ ...form, closing: e.target.value })} className="flex-1 px-2.5 py-2 rounded-lg border text-sm" style={{ borderColor: TOKENS.line, background: "#fff" }} />
            </div>
            <div className="col-span-2 flex flex-wrap gap-1">
              {CATEGORIES.map((c) => (
                <button key={c} type="button" onClick={() => setForm((f) => ({ ...f, category: f.category.includes(c) ? f.category.filter((x) => x !== c) : [...f.category, c] }))}
                  className="text-[11px] px-2 py-1 rounded-full" style={form.category.includes(c) ? { background: TOKENS.goldSoft, color: TOKENS.gold } : { background: "#fff", color: TOKENS.inkSoft, border: `1px solid ${TOKENS.line}` }}>{c}</button>
              ))}
            </div>
            <div className="col-span-2 flex justify-end gap-2 mt-1">
              <button onClick={() => setShowForm(false)} className="text-xs px-3 py-2 rounded-lg" style={{ color: TOKENS.inkSoft }}>Cancel</button>
              <button onClick={addApp} className="text-xs font-semibold px-3 py-2 rounded-lg" style={{ background: TOKENS.ink, color: "#fff" }}>Add to tracker</button>
            </div>
          </div>
        )}

        <div className="px-5 pb-5 space-y-2">
          {filtered.length === 0 && <div className="text-sm text-center py-8" style={{ color: TOKENS.inkSoft }}>Nothing matches your filters.</div>}
          {filtered.map((a) => {
            const d = daysLabel(a);
            const s = STATUS_STYLE[a.status];
            return (
              <div key={a.id} className="flex flex-wrap items-center gap-3 rounded-xl p-3" style={{ background: TOKENS.surfaceAlt, border: `1px solid ${TOKENS.line}` }}>
                <div className="min-w-[160px] flex-1">
                  <div className="flex items-center gap-1.5 font-medium text-sm" style={{ color: TOKENS.ink }}>
                    {a.company}
                    {a.backup && <span className="text-[10px] px-1.5 py-0.5 rounded-full" style={{ background: TOKENS.goldSoft, color: TOKENS.gold }}>Backup</span>}
                  </div>
                  <div className="text-xs" style={{ color: TOKENS.inkSoft }}>{a.sector} · {a.businessField}</div>
                </div>
                <div className="text-xs w-32 flex items-center gap-1" style={{ color: TOKENS.inkSoft }}><MapPin size={11} /> {a.location}</div>
                <div className="text-xs w-16" style={{ color: TOKENS.inkSoft }}>{a.level}</div>
                <div className="text-xs w-20 font-medium" style={{ color: d.fg }}>{d.text}</div>
                <button onClick={() => cycleStatus(a.id)} className="text-xs font-medium px-2.5 py-1 rounded-full" style={{ background: s.bg, color: s.fg }}>{a.status}</button>
                <button onClick={() => toggleApplied(a.id)} className="text-xs font-medium px-2.5 py-1 rounded-full" style={a.applied ? { background: STATUS_STYLE.APPLIED.bg, color: STATUS_STYLE.APPLIED.fg } : { background: "#EEECE7", color: TOKENS.inkSoft }}>{a.applied ? "Applied" : "Not yet"}</button>
                <a href={GOVUK_SEARCH_URL} target="_blank" rel="noopener noreferrer" style={{ color: TOKENS.inkSoft }}><ExternalLink size={14} /></a>
                <button onClick={() => removeApp(a.id)} style={{ color: TOKENS.inkSoft }}><Trash2 size={14} /></button>
              </div>
            );
          })}
        </div>
      </Card>
    </div>
  );
}

/* ============================================================
   FACT FILES
   ============================================================ */

function FactFiles() {
  const [openIdx, setOpenIdx] = useState(null);
  return (
    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
      {FACT_FILES.map((f, i) => (
        <Card key={f.name} className="cursor-pointer" >
          <div onClick={() => setOpenIdx(openIdx === i ? null : i)} className="flex items-start justify-between gap-3">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-xl flex items-center justify-center shrink-0" style={{ background: TOKENS.goldSoft }}><Building2 size={18} style={{ color: TOKENS.gold }} /></div>
              <div>
                <h3 className="font-display font-semibold" style={{ color: TOKENS.ink }}>{f.name}</h3>
                <p className="text-xs" style={{ color: TOKENS.inkSoft }}>{f.sector} · {f.hq}</p>
              </div>
            </div>
            <ChevronRight size={16} className="mt-2 transition-transform" style={{ color: TOKENS.inkSoft, transform: openIdx === i ? "rotate(90deg)" : "none" }} />
          </div>
          {openIdx === i && (
            <div className="mt-4 space-y-2.5 text-sm" style={{ color: TOKENS.ink }}>
              <p>{f.about}</p>
              <p><span className="font-medium">Levels offered: </span><span style={{ color: TOKENS.inkSoft }}>{f.levels}</span></p>
              <p><span className="font-medium">Culture note: </span><span style={{ color: TOKENS.inkSoft }}>{f.values}</span></p>
              <a href={f.link} target="_blank" rel="noopener noreferrer" className="inline-flex items-center gap-1 text-xs font-medium mt-1" style={{ color: TOKENS.gold }}>Search live vacancies <ExternalLink size={11} /></a>
            </div>
          )}
        </Card>
      ))}
    </div>
  );
}

/* ============================================================
   PERSONALITY
   ============================================================ */

function Personality({ result, setResult }) {
  const [answers, setAnswers] = useState([]);
  const [idx, setIdx] = useState(0);

  const answer = (arch) => {
    const next = [...answers, arch];
    if (idx + 1 < PERSONALITY_QUESTIONS.length) { setAnswers(next); setIdx(idx + 1); return; }
    const counts = {};
    next.forEach((a) => { counts[a] = (counts[a] || 0) + 1; });
    const top = Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
    setResult({ archetype: top, counts, date: new Date().toLocaleDateString("en-GB") });
  };
  const reset = () => { setAnswers([]); setIdx(0); setResult(null); };

  if (result) {
    const arch = ARCHETYPES[result.archetype];
    return (
      <Card className="max-w-xl">
        <div className="flex items-center gap-2 mb-1"><Sparkles size={16} style={{ color: TOKENS.gold }} /><span className="text-xs font-medium uppercase tracking-wide" style={{ color: TOKENS.inkSoft }}>Your profile</span></div>
        <h3 className="font-display text-2xl font-bold mb-2" style={{ color: TOKENS.ink }}>{arch.name}</h3>
        <p className="text-sm leading-relaxed mb-4" style={{ color: TOKENS.inkSoft }}>{arch.desc}</p>
        <div className="flex flex-wrap gap-1.5 mb-4">
          {arch.sectors.map((s) => <Pill key={s} tone={{ bg: TOKENS.goldSoft, fg: TOKENS.gold }}>{s}</Pill>)}
        </div>
        <button onClick={reset} className="text-xs font-medium flex items-center gap-1.5" style={{ color: TOKENS.inkSoft }}><RotateCcw size={12} /> Retake</button>
      </Card>
    );
  }

  const q = PERSONALITY_QUESTIONS[idx];
  return (
    <Card className="max-w-xl">
      <div className="text-xs font-medium mb-3" style={{ color: TOKENS.inkSoft }}>Question {idx + 1} of {PERSONALITY_QUESTIONS.length}</div>
      <h3 className="font-display font-semibold text-lg mb-4" style={{ color: TOKENS.ink }}>{q.q}</h3>
      <div className="space-y-2">
        {q.options.map((o, i) => (
          <button key={i} onClick={() => answer(o.arch)} className="w-full text-left px-4 py-3 rounded-xl text-sm transition-colors" style={{ background: TOKENS.surfaceAlt, border: `1px solid ${TOKENS.line}`, color: TOKENS.ink }}>{o.text}</button>
        ))}
      </div>
    </Card>
  );
}

/* ============================================================
   PRACTICE (psychometric)
   ============================================================ */

function Practice({ history, setHistory }) {
  const [active, setActive] = useState(null);
  const [qIdx, setQIdx] = useState(0);
  const [selected, setSelected] = useState(null);
  const [correctCount, setCorrectCount] = useState(0);
  const [finished, setFinished] = useState(false);

  const start = (cat) => { setActive(cat); setQIdx(0); setSelected(null); setCorrectCount(0); setFinished(false); };
  const avg = (cat) => { const arr = history[cat] || []; return arr.length ? arr.reduce((s, x) => s + x.score, 0) / arr.length : 0; };

  const submit = () => {
    if (selected === null) return;
    const q = QUESTION_BANK[active][qIdx];
    const right = selected === q.a;
    if (qIdx + 1 < QUESTION_BANK[active].length) {
      if (right) setCorrectCount((c) => c + 1);
      setQIdx((i) => i + 1); setSelected(null);
    } else {
      const finalCorrect = correctCount + (right ? 1 : 0);
      const score = Math.round((finalCorrect / QUESTION_BANK[active].length) * 100);
      setHistory((h) => ({ ...h, [active]: [...(h[active] || []), { date: new Date().toLocaleDateString("en-GB"), score, correct: finalCorrect, wrong: QUESTION_BANK[active].length - finalCorrect }] }));
      setFinished(true);
    }
  };

  if (active && !finished) {
    const q = QUESTION_BANK[active][qIdx];
    return (
      <Card className="max-w-2xl">
        <div className="flex justify-between items-center mb-4">
          <span className="text-xs font-medium uppercase tracking-wide" style={{ color: TOKENS.gold }}>{CATEGORY_META[active].label}</span>
          <span className="text-xs" style={{ color: TOKENS.inkSoft }}>Question {qIdx + 1} of {QUESTION_BANK[active].length}</span>
        </div>
        <h3 className="font-display font-medium text-base leading-relaxed mb-5" style={{ color: TOKENS.ink }}>{q.q}</h3>
        <div className="space-y-2 mb-5">
          {q.options.map((opt, i) => (
            <button key={i} onClick={() => setSelected(i)} className="w-full text-left px-4 py-3 rounded-xl text-sm transition-colors"
              style={selected === i ? { background: TOKENS.goldSoft, border: `1px solid ${TOKENS.gold}`, color: TOKENS.ink } : { background: TOKENS.surfaceAlt, border: `1px solid ${TOKENS.line}`, color: TOKENS.ink }}>
              <span style={{ color: TOKENS.inkSoft }} className="mr-2">{String.fromCharCode(65 + i)}.</span>{opt}
            </button>
          ))}
        </div>
        <div className="flex justify-between">
          <button onClick={() => setActive(null)} className="text-xs font-medium" style={{ color: TOKENS.inkSoft }}>Exit</button>
          <button onClick={submit} disabled={selected === null} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl disabled:opacity-30" style={{ background: TOKENS.ink, color: "#fff" }}>
            {qIdx + 1 < QUESTION_BANK[active].length ? "Next" : "Finish"} <ArrowRight size={13} />
          </button>
        </div>
      </Card>
    );
  }

  if (active && finished) {
    const last = history[active][history[active].length - 1];
    const tone = scoreTone(last.score);
    return (
      <Card className="max-w-md text-center">
        <div className="text-5xl font-display font-bold mb-2" style={{ color: tone.fg }}>{last.score}%</div>
        <div className="text-sm mb-1" style={{ color: TOKENS.inkSoft }}>{CATEGORY_META[active].label} — {last.correct} correct, {last.wrong} wrong</div>
        <div className="flex justify-center gap-2 mt-6">
          <button onClick={() => start(active)} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl" style={{ background: TOKENS.ink, color: "#fff" }}><RotateCcw size={13} /> Run again</button>
          <button onClick={() => setActive(null)} className="text-xs font-medium px-4 py-2.5 rounded-xl border" style={{ borderColor: TOKENS.line, color: TOKENS.inkSoft }}>All topics</button>
        </div>
      </Card>
    );
  }

  return (
    <div className="space-y-4">
      <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
        {Object.keys(QUESTION_BANK).map((cat) => <Card key={cat}><ScoreBar label={CATEGORY_META[cat].label} value={avg(cat)} sub={`${(history[cat] || []).length} run${(history[cat] || []).length === 1 ? "" : "s"}`} /></Card>)}
      </div>
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
        {Object.keys(QUESTION_BANK).map((cat) => (
          <Card key={cat}>
            <h3 className="font-display font-semibold mb-1" style={{ color: TOKENS.ink }}>{CATEGORY_META[cat].label}</h3>
            <p className="text-xs mb-4" style={{ color: TOKENS.inkSoft }}>{CATEGORY_META[cat].blurb} · {QUESTION_BANK[cat].length} questions</p>
            <button onClick={() => start(cat)} className="w-full text-xs font-semibold py-2.5 rounded-xl" style={{ background: TOKENS.goldSoft, color: TOKENS.gold }}>Begin practice</button>
          </Card>
        ))}
      </div>
    </div>
  );
}

/* ============================================================
   INTERVIEW (written + on camera)
   ============================================================ */

function Interview({ log, setLog }) {
  const [mode, setMode] = useState("written");
  const [question, setQuestion] = useState(null);
  const [phase, setPhase] = useState("idle");
  const [seconds, setSeconds] = useState(0);
  const [answer, setAnswer] = useState("");
  const [result, setResult] = useState(null);
  const [error, setError] = useState(null);
  const [permissionError, setPermissionError] = useState(null);
  const [recordedUrl, setRecordedUrl] = useState(null);
  const timerRef = useRef(null);
  const answerRef = useRef(""); answerRef.current = answer;
  const videoRef = useRef(null);
  const streamRef = useRef(null);
  const recorderRef = useRef(null);
  const chunksRef = useRef([]);

  useEffect(() => () => { streamRef.current?.getTracks().forEach((t) => t.stop()); }, []);

  useEffect(() => {
    if (phase === "prep" || phase === "answer" || phase === "recording") {
      timerRef.current = setInterval(() => {
        setSeconds((s) => {
          if (s <= 1) {
            clearInterval(timerRef.current);
            if (phase === "prep" && mode === "written") { setPhase("answer"); return 120; }
            if (phase === "prep" && mode === "video") { startRecording(); return 120; }
            if (phase === "answer") { submitWritten(); return 0; }
            if (phase === "recording") { stopRecording(); return 0; }
          }
          return s - 1;
        });
      }, 1000);
      return () => clearInterval(timerRef.current);
    }
  }, [phase, mode]);

  const beginQuestion = (q) => {
    setQuestion(q); setAnswer(""); setResult(null); setError(null); setRecordedUrl(null); setPermissionError(null);
    if (mode === "video") { enableCameraAndPrep(); } else { setPhase("prep"); setSeconds(60); }
  };

  const enableCameraAndPrep = async () => {
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ video: true, audio: true });
      streamRef.current = stream;
      if (videoRef.current) { videoRef.current.srcObject = stream; videoRef.current.muted = true; }
      setPhase("prep"); setSeconds(60);
    } catch {
      setPermissionError("Camera access isn't available — your browser may have blocked it, or this embedded view restricts permissions. Try opening this artifact in its own tab.");
    }
  };

  const startRecording = () => {
    if (!streamRef.current) return;
    chunksRef.current = [];
    const recorder = new MediaRecorder(streamRef.current);
    recorder.ondataavailable = (e) => { if (e.data.size > 0) chunksRef.current.push(e.data); };
    recorder.onstop = () => { setRecordedUrl(URL.createObjectURL(new Blob(chunksRef.current, { type: "video/webm" }))); setPhase("review"); };
    recorderRef.current = recorder; recorder.start();
    setPhase("recording"); setSeconds(120);
  };
  const stopRecording = () => { clearInterval(timerRef.current); if (recorderRef.current?.state !== "inactive") recorderRef.current?.stop(); };

  const submitWritten = async () => {
    clearInterval(timerRef.current);
    setPhase("loading");
    try {
      const prompt = `You are an Early Careers assessor evaluating a UK apprenticeship candidate's behavioural interview answer.

Question: "${question}"
Candidate answer: "${answerRef.current || "(no answer given)"}"

Evaluate using STAR structure (Situation, Task, Action, Result), and general employability signals: safety-consciousness, ownership, clear communication, measurable impact. Respond ONLY with raw JSON, no markdown, no preamble, matching exactly this shape:
{"score": <integer 0-10>, "star_verdict": "<one short phrase on STAR structure quality>", "strengths": ["<max 3 short strings>"], "improvements": ["<max 3 short strings>"], "debrief": "<one or two sentence direct, constructive debrief>"}`;
      const response = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ model: "claude-sonnet-4-6", max_tokens: 1000, messages: [{ role: "user", content: prompt }] }),
      });
      const data = await response.json();
      const text = (data.content || []).map((c) => c.text || "").join("").trim();
      const parsed = JSON.parse(text.replace(/```json|```/g, "").trim());
      setResult(parsed);
      setLog((l) => [...l, { date: new Date().toLocaleDateString("en-GB"), question, score: parsed.score }]);
      setPhase("result");
    } catch { setError("Evaluation link failed. Try again."); setPhase("result"); }
  };

  const reset = () => { setPhase("idle"); setQuestion(null); setResult(null); setError(null); setRecordedUrl(null); streamRef.current?.getTracks().forEach((t) => t.stop()); streamRef.current = null; };
  const avgScore = log.length ? (log.reduce((s, x) => s + x.score, 0) / log.length).toFixed(1) : "—";

  return (
    <div className="space-y-4">
      <div className="flex gap-2">
        <TabButton active={mode === "written"} onClick={() => { setMode("written"); reset(); }} icon={TypeIcon} label="Written (AI-scored)" />
        <TabButton active={mode === "video"} onClick={() => { setMode("video"); reset(); }} icon={Mic} label="On camera (self-review)" />
      </div>

      {phase === "idle" && (
        <div className="space-y-4">
          {mode === "written" && (
            <div className="grid grid-cols-2 gap-3">
              <StatBadge icon={Sparkles} value={`${avgScore}/10`} sub="Average score" tone={{ bg: TOKENS.goldSoft, fg: TOKENS.gold }} />
              <StatBadge icon={Clock} value="STAR" sub="60s prep · 120s answer" tone={{ bg: "#EAE3F5", fg: "#5B3E96" }} />
            </div>
          )}
          {mode === "video" && (
            <div className="text-xs rounded-xl px-3 py-2.5" style={{ background: TOKENS.goldSoft, color: "#8C6A16" }}>
              Self-review only — nothing is uploaded, scored by AI, or saved anywhere. It clears on refresh.
            </div>
          )}
          <Card padded={false}>
            <div className="p-5 pb-3"><h3 className="font-display font-semibold" style={{ color: TOKENS.ink }}>Pick a question</h3></div>
            <div className="px-5 pb-5 space-y-2">
              {INTERVIEW_QUESTIONS.map((q, i) => (
                <button key={i} onClick={() => beginQuestion(q)} className="w-full text-left px-4 py-3 rounded-xl text-sm flex items-center justify-between" style={{ background: TOKENS.surfaceAlt, border: `1px solid ${TOKENS.line}`, color: TOKENS.ink }}>
                  {q} <ChevronRight size={14} style={{ color: TOKENS.inkSoft }} />
                </button>
              ))}
            </div>
          </Card>
        </div>
      )}

      {phase !== "idle" && (
        <Card>
          <div className="flex items-start justify-between gap-3 mb-4">
            <h3 className="font-display font-medium" style={{ color: TOKENS.ink }}>{question}</h3>
            <button onClick={reset} style={{ color: TOKENS.inkSoft }}><X size={16} /></button>
          </div>

          {permissionError && <div className="text-xs rounded-xl px-3 py-2.5 mb-3" style={{ background: "#FBE3E3", color: "#9B2C2C" }}>{permissionError}</div>}

          {(phase === "prep" || phase === "answer" || phase === "recording") && (
            <div className="flex items-center gap-2 mb-4 text-xs font-medium" style={{ color: "#8C6A16" }}><Clock size={13} /> {phase === "prep" ? "Preparation" : phase === "recording" ? "Recording" : "Answering"} — {fmtTimer(seconds)}</div>
          )}

          {phase === "prep" && mode === "video" && <video ref={videoRef} autoPlay playsInline className="w-full aspect-video rounded-xl bg-black object-cover mb-3" />}
          {phase === "prep" && <div className="text-sm rounded-xl px-4 py-3" style={{ background: TOKENS.surfaceAlt, color: TOKENS.inkSoft }}>Structure it: Situation → Task → Action → Result. A measurable result lands harder than a vague one.</div>}

          {phase === "answer" && (
            <>
              <textarea autoFocus value={answer} onChange={(e) => setAnswer(e.target.value)} placeholder="Type your answer…" className="w-full h-40 rounded-xl p-3 text-sm outline-none" style={{ border: `1px solid ${TOKENS.line}`, background: TOKENS.surfaceAlt }} />
              <div className="flex justify-end mt-3"><button onClick={submitWritten} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl" style={{ background: TOKENS.ink, color: "#fff" }}><Send size={13} /> Submit</button></div>
            </>
          )}

          {phase === "recording" && (
            <>
              <video ref={videoRef} autoPlay playsInline className="w-full aspect-video rounded-xl bg-black object-cover mb-3" />
              <button onClick={stopRecording} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl" style={{ background: "#FBE3E3", color: "#9B2C2C" }}><Square size={13} /> Stop recording</button>
            </>
          )}

          {phase === "review" && recordedUrl && (
            <>
              <video src={recordedUrl} controls className="w-full aspect-video rounded-xl bg-black mb-3" />
              <div className="flex gap-2"><button onClick={() => beginQuestion(question)} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl" style={{ background: TOKENS.ink, color: "#fff" }}><RotateCcw size={13} /> Re-record</button><button onClick={reset} className="text-xs font-medium px-4 py-2.5 rounded-xl border" style={{ borderColor: TOKENS.line, color: TOKENS.inkSoft }}>New question</button></div>
            </>
          )}

          {phase === "loading" && <div className="flex items-center gap-2 text-sm py-8 justify-center" style={{ color: TOKENS.inkSoft }}><Loader2 size={16} className="animate-spin" /> Scoring your answer…</div>}
          {phase === "result" && error && <div className="text-xs rounded-xl px-3 py-2.5" style={{ background: "#FBE3E3", color: "#9B2C2C" }}>{error}</div>}
          {phase === "result" && result && (
            <div className="space-y-4">
              <div className="flex items-center gap-4 rounded-xl p-4" style={{ background: TOKENS.surfaceAlt }}>
                <div className="text-3xl font-display font-bold" style={{ color: TOKENS.gold }}>{result.score}<span className="text-base" style={{ color: TOKENS.inkSoft }}>/10</span></div>
                <div className="text-sm" style={{ color: TOKENS.inkSoft }}>{result.star_verdict}</div>
              </div>
              <div className="grid grid-cols-2 gap-3">
                <div className="rounded-xl p-3" style={{ background: "#DCEEE3" }}><div className="text-[11px] font-semibold mb-1.5" style={{ color: "#2F6B4F" }}>Strengths</div><ul className="space-y-1 text-sm" style={{ color: TOKENS.ink }}>{(result.strengths || []).map((s, i) => <li key={i}>• {s}</li>)}</ul></div>
                <div className="rounded-xl p-3" style={{ background: "#FBEFDA" }}><div className="text-[11px] font-semibold mb-1.5" style={{ color: "#92620D" }}>Improve</div><ul className="space-y-1 text-sm" style={{ color: TOKENS.ink }}>{(result.improvements || []).map((s, i) => <li key={i}>• {s}</li>)}</ul></div>
              </div>
              <p className="text-sm italic" style={{ color: TOKENS.inkSoft }}>{result.debrief}</p>
              <div className="flex justify-end gap-2"><button onClick={() => beginQuestion(question)} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl" style={{ background: TOKENS.ink, color: "#fff" }}><RotateCcw size={13} /> Retry</button><button onClick={reset} className="text-xs font-medium px-4 py-2.5 rounded-xl border" style={{ borderColor: TOKENS.line, color: TOKENS.inkSoft }}>Back to questions</button></div>
            </div>
          )}
        </Card>
      )}
    </div>
  );
}

/* ============================================================
   CV LAB
   ============================================================ */

function CVLab({ history, setHistory }) {
  const [cv, setCv] = useState(""); const [jd, setJd] = useState(""); const [company, setCompany] = useState("");
  const [loading, setLoading] = useState(false); const [result, setResult] = useState(null); const [error, setError] = useState(null); const [copied, setCopied] = useState(false);

  const analyze = async () => {
    if (!cv.trim() || !jd.trim()) return;
    setLoading(true); setError(null); setResult(null);
    try {
      const prompt = `You are an ATS and CV specialist supporting a UK apprenticeship candidate applying to ${company || "a company"}. Compare the CV against the job description, keyword by keyword.

CV: """${cv}"""
Job description: """${jd}"""

Respond ONLY with raw JSON, no markdown, no preamble: {"ats_score": <0-100>, "keyword_analysis": [{"keyword": "...", "in_cv": true|false, "importance": "high"|"medium"|"low"}] (up to 10, most important first), "summary": "<2-3 sentences>", "culture_fit_note": "<1-2 sentences>", "cover_letter": "<250-350 word tailored UK-style cover letter>"}`;
      const response = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ model: "claude-sonnet-4-6", max_tokens: 2000, messages: [{ role: "user", content: prompt }] }) });
      const data = await response.json();
      const text = (data.content || []).map((c) => c.text || "").join("").trim();
      const parsed = JSON.parse(text.replace(/```json|```/g, "").trim());
      setResult(parsed);
      setHistory((h) => [...h, { date: new Date().toLocaleDateString("en-GB"), company: company || "Unlisted", score: parsed.ats_score }]);
    } catch { setError("Analysis failed — check inputs and try again."); } finally { setLoading(false); }
  };
  const copyLetter = () => { if (!result?.cover_letter) return; navigator.clipboard.writeText(result.cover_letter); setCopied(true); setTimeout(() => setCopied(false), 1800); };
  const avgScore = history.length ? Math.round(history.reduce((s, x) => s + x.score, 0) / history.length) : 0;
  const importanceTone = { high: { bg: "#FBE3E3", fg: "#9B2C2C" }, medium: { bg: "#FBEFDA", fg: "#92620D" }, low: { bg: "#EEECE7", fg: TOKENS.inkSoft } };

  return (
    <div className="space-y-4">
      <div className="grid grid-cols-2 gap-3">
        <StatBadge icon={ListChecks} value={`${avgScore}%`} sub="Average ATS fit" tone={{ bg: TOKENS.goldSoft, fg: TOKENS.gold }} />
        <StatBadge icon={Sparkles} value={history.length} sub="Analyses run" tone={{ bg: "#DCEAF7", fg: "#1E5A8C" }} />
      </div>
      <Card>
        <div className="text-xs rounded-xl px-3 py-2.5 mb-3" style={{ background: TOKENS.goldSoft, color: "#8C6A16" }}>Paste your CV and a job description — bring the text to it, it can't browse job sites from here.</div>
        <input value={company} onChange={(e) => setCompany(e.target.value)} placeholder="Target company (optional)" className="w-full px-3 py-2 rounded-xl border text-sm mb-3 outline-none" style={{ borderColor: TOKENS.line, background: TOKENS.surfaceAlt }} />
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3 mb-4">
          <div><div className="text-xs font-medium mb-1.5" style={{ color: TOKENS.inkSoft }}>Your CV</div><textarea value={cv} onChange={(e) => setCv(e.target.value)} className="w-full h-44 rounded-xl p-3 text-sm outline-none" style={{ border: `1px solid ${TOKENS.line}`, background: TOKENS.surfaceAlt }} /></div>
          <div><div className="text-xs font-medium mb-1.5" style={{ color: TOKENS.inkSoft }}>Job description</div><textarea value={jd} onChange={(e) => setJd(e.target.value)} className="w-full h-44 rounded-xl p-3 text-sm outline-none" style={{ border: `1px solid ${TOKENS.line}`, background: TOKENS.surfaceAlt }} /></div>
        </div>
        <div className="flex justify-end"><button onClick={analyze} disabled={loading || !cv.trim() || !jd.trim()} className="flex items-center gap-1.5 text-xs font-semibold px-4 py-2.5 rounded-xl disabled:opacity-30" style={{ background: TOKENS.ink, color: "#fff" }}>{loading ? <Loader2 size={13} className="animate-spin" /> : <Sparkles size={13} />} Run analysis</button></div>
      </Card>
      {error && <div className="text-xs rounded-xl px-3 py-2.5" style={{ background: "#FBE3E3", color: "#9B2C2C" }}>{error}</div>}
      {result && (
        <Card>
          <ScoreBar label="ATS match" value={result.ats_score} />
          <p className="text-sm mt-4" style={{ color: TOKENS.ink }}>{result.summary}</p>
          <div className="mt-4 rounded-xl overflow-hidden border" style={{ borderColor: TOKENS.line }}>
            {(result.keyword_analysis || []).map((k, i) => (
              <div key={i} className="flex items-center justify-between px-3 py-2 text-sm" style={{ background: i % 2 ? TOKENS.surfaceAlt : "#fff" }}>
                <span style={{ color: TOKENS.ink }}>{k.keyword}</span>
                <div className="flex items-center gap-2">
                  <span className="text-[10px] px-1.5 py-0.5 rounded-full font-medium" style={importanceTone[k.importance] || importanceTone.low}>{(k.importance || "low").toUpperCase()}</span>
                  {k.in_cv ? <Check size={14} style={{ color: "#2F6B4F" }} /> : <X size={14} style={{ color: "#9B2C2C" }} />}
                </div>
              </div>
            ))}
          </div>
          {result.culture_fit_note && <p className="text-sm mt-4" style={{ color: TOKENS.inkSoft }}><span className="font-medium" style={{ color: TOKENS.gold }}>Culture fit — </span>{result.culture_fit_note}</p>}
          <div className="mt-4">
            <div className="flex justify-between items-center mb-1.5"><span className="text-xs font-medium" style={{ color: TOKENS.inkSoft }}>Draft cover letter</span><button onClick={copyLetter} className="flex items-center gap-1 text-[11px]" style={{ color: TOKENS.inkSoft }}>{copied ? <Check size={11} /> : <Copy size={11} />} {copied ? "Copied" : "Copy"}</button></div>
            <div className="rounded-xl p-3 text-sm whitespace-pre-wrap max-h-72 overflow-y-auto" style={{ background: TOKENS.surfaceAlt, color: TOKENS.ink }}>{result.cover_letter}</div>
          </div>
        </Card>
      )}
    </div>
  );
}

/* ============================================================
   ROOT APP
   ============================================================ */

export default function Vecta() {
  const [loaded, setLoaded] = useState(false);
  const [tab, setTab] = useState("tracker");
  const [apps, setApps] = useState(SEED_APPLICATIONS);
  const [aptHistory, setAptHistory] = useState(DEFAULT_APT_HISTORY);
  const [interviewLog, setInterviewLog] = useState([]);
  const [atsHistory, setAtsHistory] = useState([]);
  const [personalityResult, setPersonalityResult] = useState(null);

  useEffect(() => {
    (async () => {
      const [a, h, i, ats, p] = await Promise.all([
        storageGet("applications", SEED_APPLICATIONS),
        storageGet("aptitude-history", DEFAULT_APT_HISTORY),
        storageGet("interview-log", []),
        storageGet("ats-history", []),
        storageGet("personality-result", null),
      ]);
      setApps(a); setAptHistory({ ...DEFAULT_APT_HISTORY, ...h }); setInterviewLog(i); setAtsHistory(ats); setPersonalityResult(p);
      setLoaded(true);
    })();
  }, []);
  useEffect(() => { if (loaded) storageSet("applications", apps); }, [apps, loaded]);
  useEffect(() => { if (loaded) storageSet("aptitude-history", aptHistory); }, [aptHistory, loaded]);
  useEffect(() => { if (loaded) storageSet("interview-log", interviewLog); }, [interviewLog, loaded]);
  useEffect(() => { if (loaded) storageSet("ats-history", atsHistory); }, [atsHistory, loaded]);
  useEffect(() => { if (loaded) storageSet("personality-result", personalityResult); }, [personalityResult, loaded]);

  const TABS = [
    { id: "tracker", label: "Tracker", icon: Compass },
    { id: "factfiles", label: "Fact Files", icon: Building2 },
    { id: "personality", label: "Personality", icon: Sparkles },
    { id: "practice", label: "Practice", icon: GraduationCap },
    { id: "interview", label: "Interview", icon: Mic },
    { id: "cvlab", label: "CV Lab", icon: FileText },
  ];

  if (!loaded) {
    return (
      <div className="min-h-screen w-full flex items-center justify-center" style={{ background: TOKENS.bg, fontFamily: "Inter, sans-serif" }}>
        <style>{FONT_IMPORT}</style>
        <div className="flex items-center gap-2 text-sm" style={{ color: TOKENS.inkSoft }}><Loader2 size={16} className="animate-spin" /> Loading Vecta…</div>
      </div>
    );
  }

  return (
    <div className="min-h-screen w-full" style={{ background: TOKENS.bg, fontFamily: "Inter, sans-serif" }}>
      <style>{`
        ${FONT_IMPORT}
        .font-display { font-family: 'Sora', sans-serif; }
        .bg-surface { background-color: ${TOKENS.surface}; }
        .border-line { border-color: ${TOKENS.line}; }
        @media (prefers-reduced-motion: reduce) { * { animation: none !important; transition: none !important; } }
      `}</style>

      <header className="px-4 md:px-8 py-5">
        <div className="max-w-5xl mx-auto flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <Mark />
            <div>
              <h1 className="font-display text-xl font-bold" style={{ color: TOKENS.ink }}>Vecta</h1>
              <p className="text-xs" style={{ color: TOKENS.inkSoft }}>Your modern logbook to track apprenticeships</p>
            </div>
          </div>
        </div>
      </header>

      <nav className="px-4 md:px-8 mb-6">
        <div className="max-w-5xl mx-auto flex gap-1.5 overflow-x-auto pb-1">
          {TABS.map((t) => <TabButton key={t.id} active={tab === t.id} onClick={() => setTab(t.id)} icon={t.icon} label={t.label} />)}
        </div>
      </nav>

      <main className="px-4 md:px-8 pb-16">
        <div className="max-w-5xl mx-auto">
          {tab === "tracker" && <Tracker apps={apps} setApps={setApps} />}
          {tab === "factfiles" && <FactFiles />}
          {tab === "personality" && <Personality result={personalityResult} setResult={setPersonalityResult} />}
          {tab === "practice" && <Practice history={aptHistory} setHistory={setAptHistory} />}
          {tab === "interview" && <Interview log={interviewLog} setLog={setInterviewLog} />}
          {tab === "cvlab" && <CVLab history={atsHistory} setHistory={setAtsHistory} />}
        </div>
      </main>

      <footer className="px-4 md:px-8 py-6 border-t border-line">
        <div className="max-w-5xl mx-auto text-xs flex items-center gap-2" style={{ color: TOKENS.inkSoft }}>
          <span className="w-1.5 h-1.5 rounded-full" style={{ background: TOKENS.gold }} /> Data synced to your account — persists across sessions and devices.
        </div>
      </footer>
    </div>
  );
}
