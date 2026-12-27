/**
 * ==============================================================================
 * AUPA DEPT. RESEARCH, LECTURES & SCHOLAR SUPPORT HUB
 * Built directly from AUPA WhatsApp Group Faculty & Alumni Discussions:
 *   - Prof. Dr. R. Asokamani (DFT Lecture Series & Job Forwarding)
 *   - Prof. A. Senthil Kumar (Mentoring, Books/Lit, Shared Labs IITM/CSIR/Sathyabama/MU,
 *     Formal VC Representation, 2nd-Yr M.Sc. CSIR-NET Coaching)
 *   - Dr. Raj (CMRG 2025, >50% Non-Stipendiary Ph.D. Scholars, Industry CSR Funds)
 *   - Prof. Ramasamy Jayavel, Mr. Veerabagu & Mr. Arumugam Kumar (Internships & Talks)
 * ==============================================================================
 */

(function () {
  'use strict';

  const STORAGE_KEYS = {
    PLEDGES: 'aupa_rh_csr_pledges_v1',
    FACILITY_LOGS: 'aupa_rh_facility_logs_v1',
    TALKS: 'aupa_rh_talks_v1',
    RSVPS: 'aupa_rh_talk_rsvps_v1',
    MENTORS: 'aupa_rh_csir_mentors_v1',
    SYLLABUS: 'aupa_rh_csir_syllabus_v1',
    ENDORSED: 'aupa_rh_endorsed_v1'
  };

  const PORTAL_URL = 'https://aupa-alumni.pages.dev';
  const ARUMUGA_METALLURGY_LINK = 'https://www.linkedin.com/posts/metallurgicalengineering-metallurgy-share-7537851783684063232-4Lt9?utm_medium=ios_app&rcm=ACoAAAS6RN0BgKVsfnz_pTbUNlpCUVaezkAmnzM&utm_source=social_share_send&utm_campaign=whatsapp';

  const PARTNER_LABS = [
    {
      id: 'lab-iitm',
      name: 'IIT Madras — SAIF & Dept. of Physics',
      city: 'Guindy / Adyar, Chennai',
      type: 'National Institute (Next Door to CEG)',
      instruments: ['HR-XRD', 'FE-SEM / HR-TEM', 'XPS', 'SQUID / VSM', 'Raman & PL'],
      note: 'Affordable external academic user rates; walking distance from CEG Physics.',
      url: 'https://saif.iitm.ac.in/'
    },
    {
      id: 'lab-csir',
      name: 'CSIR Labs Cluster (CLRI, SERC, CECRI Chennai)',
      city: 'Adyar / Taramani / Karaikudi',
      type: 'CSIR National Laboratories',
      instruments: ['Surface Characterization', 'Electrochemical Impedance', 'FT-IR / TGA-DSC', 'Materials Testing'],
      note: 'Ideal for collaborative CSIR testing & joint Ph.D. co-guidance.',
      url: 'https://www.clri.org/'
    },
    {
      id: 'lab-sathyabama',
      name: 'Sathyabama University — Centre for Nanoscience & Nanotechnology',
      city: 'OMR, Chennai',
      type: 'Partner University Facility',
      instruments: ['FESEM + EDAX', 'XRD', 'AFM', 'Thin Film Coating', 'UV-Vis-NIR'],
      note: 'Accessible external researcher slots for nanomaterials & thin-film studies.',
      url: 'https://www.sathyabama.ac.in/'
    },
    {
      id: 'lab-madras-univ',
      name: 'University of Madras (Guindy Campus) — Physics & Crystallography',
      city: 'Guindy, Chennai',
      type: 'Neighboring University Dept.',
      instruments: ['Single Crystal XRD', 'Dielectric / Impedance', 'Crystal Growth', 'Thermal Analysis'],
      note: 'Immediate neighbor to CEG campus with strong crystal growth & materials heritage.',
      url: 'https://www.unom.ac.in/'
    },
    {
      id: 'lab-igcar',
      name: 'IGCAR & DAE-BRNS Facilities',
      city: 'Kalpakkam, Tamil Nadu',
      type: 'National Nuclear & Materials Lab',
      instruments: ['Ion Beam / Irradiation', 'Mossbauer / Positron', 'High-Temp XRD', 'Radiation Dosimetry'],
      note: 'Collaborative research access for Nuclear, Radiation & Condensed Matter Physics.',
      url: 'https://www.igcar.gov.in/'
    },
    {
      id: 'lab-istem',
      name: 'I-STEM National Research Equipment Portal',
      city: 'Pan-India (Govt. of India)',
      type: 'National Lab Booking Network',
      instruments: ['Book Govt. Funded Labs', 'Pay-Per-Sample Slots', 'Cost Receipts for VC Dossier'],
      note: 'Official Govt. portal to locate & book nearest idle instruments with transparent invoices.',
      url: 'https://www.istem.gov.in/'
    }
  ];

  const SEED_PLEDGES = [
    {
      id: 'RH-PLEDGE-012',
      type: 'Job & Placement Forwarding',
      contributor: 'AUPA Alumni Career Desk (TTK Prestige Ltd. — Hosur)',
      batchOrg: 'Shared in AUPA WhatsApp Group (Dec 2026)',
      amountInr: 0,
      inKind: 'Head Maintenance Manager & Shift Supervisor (3 Shift Operation) — Robotics, PLC, Press Machine, Electrical & TPM at TTK Prestige Ltd., Hosur',
      notes: 'Send resume to rajachockalingam@ttkprestige.com. Full flyers posted in Jobs Hub (#jobs?id=JOB-AUPA-010 & #jobs?id=JOB-AUPA-011).',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-010',
      timestamp: '2026-12-21 09:01:48 IST',
      endorsements: 1
    },
    {
      id: 'RH-PLEDGE-011',
      type: 'Job & Placement Forwarding',
      contributor: 'AUPA Alumni Career Desk (TNPSC Combined Technical Services – II)',
      batchOrg: 'Notification No. 14/2026 • 1,166 Permanent Govt. Posts',
      amountInr: 0,
      inKind: 'TNPSC 1,166 Permanent Technical Posts (No Interview): TNPDCL/TNEB (948 incl. Tester Chemical 92 & AE), GCC (122), TWAD & Others (96 incl. Hydro Geologist)',
      notes: 'Pay ₹21,100–₹1,78,000/mo. CBT & Certificate Verification. Last Date: 06 Jan 2027 (11:59 PM). Apply at https://www.tnpsc.gov.in / https://apply.tnpscexams.in.',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-012',
      timestamp: '2026-12-21 09:02:00 IST',
      endorsements: 1
    },
    {
      id: 'RH-PLEDGE-010',
      type: 'Books & Library Support',
      contributor: 'Global AUPA Alumni (India, UK & USA) — via Prof. Dr. R. Asokamani',
      batchOrg: 'Senior Students, Faculty & Scientists (Delhi, Mumbai, Hyderabad, Bangalore, UK & USA)',
      amountInr: 130000,
      inKind: 'Specialized Physics Library Books handed over to then-VC Prof. Velraj & HOD (historic photo in Memories #memories)',
      notes: 'Donated wholeheartedly without asking for receipts. Next step: faculty to share broad upcoming research areas so alumni can curate a targeted list of recent-topic library books.',
      url: 'https://aupa-alumni.pages.dev/#patron-update-dec2026',
      timestamp: '2026-12-19 22:03:00 IST',
      endorsements: 5
    },
    {
      id: 'RH-PLEDGE-009',
      type: 'Job & Placement Forwarding',
      contributor: 'Mr. R. Arumuga Kumar (BARC Recruitment 2027 — Scientific Officer)',
      batchOrg: '1996–1998 M.Sc Materials Science • Divisional Manager (Special Process), TAFE Ltd',
      amountInr: 0,
      inKind: 'BARC OCES-2027 & DGFS-2027 Recruitment — Scientific Officer (Group A) for Science PGs (Physics, Chemistry, Biosciences, Geology) & Engineering Graduates',
      notes: '₹74,000/mo stipend during training; Pay Level 10 (~₹1,37,000/mo at Mumbai) after training. CBT (13–14 Mar 2027) or GATE 2025/2026/2027. Last Date: 12 Jan 2027 (barcocesexam.in).',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-009',
      timestamp: '2026-12-18 11:34:00 IST',
      endorsements: 1
    },
    {
      id: 'RH-PLEDGE-008',
      type: 'Job & Placement Forwarding',
      contributor: 'Mrs. M. Geetha Lakshmi (Fully Funded Ph.D. — MCUT Taiwan)',
      batchOrg: '1997–1999 M.Sc Materials Science • Scientific Information Specialist (SME), Elsevier',
      amountInr: 0,
      inKind: 'Fully Funded Ph.D. Researchers in Electrochemical Research Group (Electrochemical Sensors/Biosensors, HER & OER, SERS, Energy Storage) at Ming Chi Univ. of Technology, Taiwan',
      notes: 'Tuition waiver + Monthly stipend 15,000 + 6,000 NTD (≈ 650 USD) + Free accommodation. Contact Prof. Mani Govindasamy by Jan 15, 2027.',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-008',
      timestamp: '2026-12-16 11:30:00 IST',
      endorsements: 1
    },
    {
      id: 'RH-PLEDGE-007',
      type: 'Job & Placement Forwarding',
      contributor: 'Mr. R. Arumuga Kumar (MIDHANI Special Recruitment Drive)',
      batchOrg: '1996–1998 M.Sc Materials Science • Divisional Manager (Special Process), TAFE Ltd',
      amountInr: 0,
      inKind: 'MIDHANI PSU Special Recruitment Drive (17 SC/ST/OBC Backlog Posts — Sr. Manager, Manager, Dy. Manager, Asst. Manager in Metallurgy/Material Science/Mech/Prod & Technical Staff)',
      notes: 'Ministry of Defence Mini Ratna-I PSU recruitment notification shared by Mr. R. Arumuga Kumar. Cut-off: 09 Dec 2026; Last Date: 08 Jan 2027 (www.midhani-india.in).',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-007',
      timestamp: '2026-12-16 10:45:00 IST',
      endorsements: 1
    },
    {
      id: 'RH-PLEDGE-005',
      type: 'Books & Literature Support',
      contributor: 'Dr. K. Senthil Kumar & Dr. Raj (Quantum Tech Interdisciplinary Reference)',
      batchOrg: '1982 Ph.D. & CEG Physics Faculty',
      amountInr: 0,
      inKind: 'Quantum Technology (QT) Interdisciplinary Curriculum & Standard Reference Literature (Nielsen & Chuang, Griffiths, Preskill Notes)',
      notes: 'Addressing IISc Professor concern (Education TIMES 5th para) on motivating 2nd-year UG engineering & physics scholars in Quantum Technology vs AI. Physics Dept leading multi-disciplinary course structures and compiling standard reference textbooks.',
      url: 'https://aupa-alumni.pages.dev/#msc-physics',
      timestamp: '2026-12-14 11:45:00 IST',
      endorsements: 7
    },
    {
      id: 'RH-PLEDGE-006',
      type: 'Job & Placement Forwarding',
      contributor: 'Mr. R. Arumuga Kumar (Senior Engineer Metallurgical Lab Vacancy)',
      batchOrg: '1996–1998 M.Sc Materials Science • Divisional Manager (Special Process), TAFE Ltd',
      amountInr: 0,
      inKind: 'Senior Engineer Metallurgical Lab Vacancy at Ranjangaon, Pune (4-5 yrs exp in Steel/Forging, QC, Failure Analysis, Carburised parts & Spectrometer)',
      notes: 'Job opening shared by Mr. R. Arumuga Kumar for Materials Science & Metallurgical Engineers. Contact: +91 9922404800.',
      url: 'https://aupa-alumni.pages.dev/#jobs?id=JOB-AUPA-006',
      timestamp: '2026-12-14 11:30:00 IST',
      endorsements: 6
    },
    {
      id: 'RH-PLEDGE-004',
      type: 'Books & Literature Support',
      contributor: 'Mr. R. Arumuga Kumar (Metallurgy & Alloying Reference)',
      batchOrg: '1996–1998 M.Sc Materials Science • Divisional Manager (Special Process), TAFE Ltd',
      amountInr: 0,
      inKind: 'Effects of Common Alloying Elements in Steel — Metallurgical Engineering Guide (C, Cr, Co, Mo, Ni, P, Si, S, Ta, Ti, W, V)',
      notes: 'Shared via AUPA WhatsApp Group by Mr. R. Arumuga Kumar for M.Sc. Materials Science, Physics & metallurgy scholars: explains how 12 key alloying elements influence steel tensile strength, hardness, hardenability, toughness, red-hardness, corrosion & scaling resistance, carbide stabilization, and machinability.',
      url: ARUMUGA_METALLURGY_LINK,
      timestamp: '2026-12-14 10:25:00 IST',
      endorsements: 5
    },
    {
      id: 'RH-PLEDGE-003',
      type: 'Books & Literature Support',
      contributor: 'Mr. Sivakumar C (GATE Study Pack & Question Bank)',
      batchOrg: '2018–2020 M.Sc Materials Science',
      amountInr: 0,
      inKind: 'GATE Reference Books, Polymer & Materials Science Texts, Syllabi & Combined Question Papers (till 2021)',
      notes: 'Shared via AUPA WhatsApp Group for students & alumni preparing for GATE: includes V. Raghavan, Callister, Gowariker, Billmeyer, Joel R. Fried, Anil Kumar & Gupta, Crawford, Wiley EM/GA, Polymer test series, and combined previous GATE question papers & keys till 2021.',
      url: 'https://drive.google.com/drive/folders/10m_ekaw35Ybs1o-xzCCVX3zYJhEY6R4p',
      timestamp: '2026-12-04 10:30:00 IST',
      endorsements: 8
    },
    {
      id: 'RH-PLEDGE-001',
      type: 'Books & Literature Support',
      contributor: 'Prof. A. Senthil Kumar & Senior Alumni Circle',
      batchOrg: '1980 M.Sc • Former Director, IIRS (ISRO)',
      amountInr: 0,
      inKind: 'Curated Textbooks, Reference Literature & Student Award Coordination',
      notes: 'Focusing Alumni energy on mentoring, books/literature purchase, and competitive exam coaching rather than third-party repair liabilities.',
      timestamp: '2026-12-04 07:00:00 IST',
      endorsements: 6
    },
    {
      id: 'RH-PLEDGE-002',
      type: 'Non-Stipendiary Ph.D. Scholar Aid',
      contributor: 'CEG Physics Dept. Faculty & Industry Alumni Call',
      batchOrg: 'Dept. of Physics (CMRG 2025 Initiative)',
      amountInr: 0,
      inKind: 'Industry CSR Sponsorship Target for Non-Stipendiary Ph.D. Scholars',
      notes: 'Over 50% of current Ph.D. scholars work without stipends. Industry alumni can pledge CSR fellowships or testing fee sponsorships below.',
      timestamp: '2026-12-04 07:05:00 IST',
      endorsements: 5
    }
  ];

  const SEED_FACILITY_LOGS = [
    {
      id: 'RH-FAC-001',
      mode: 'expenditure',
      instrument: 'XRD & Surface Characterization (Sample Benchmark)',
      institute: 'IIT Madras SAIF / CSIR Chennai',
      costInr: 4500,
      samples: 3,
      loggedBy: 'Dept. Research Reference Entry',
      notes: 'Tracking external lab expenses helps build an evidence-backed dossier for formal VC representation on upgrading in-house CEG Physics instruments.',
      timestamp: '2026-12-04 07:00:00 IST'
    }
  ];

  const SEED_TALKS = [
    {
      id: 'RH-TALK-001',
      category: 'Lecture Series',
      title: 'Exhaustive Lecture Series on Density Functional Theory (DFT)',
      speaker: 'Senior Research Alumni & Computational Physics Resource Team',
      format: 'Multi-Part Exhaustive Series (Online + CEG Dept.)',
      schedule: 'Upcoming • Coordinated via AUPA',
      description: 'Warmly welcomed by Patron Prof. Dr. R. Asokamani — an exhaustive DFT series covering electronic structure, band gaps, crystal properties, and hands-on computational tools for M.Sc. & Ph.D. scholars.',
      link: '',
      rsvpCount: 14,
      timestamp: '2026-12-04 07:00:00 IST'
    },
    {
      id: 'RH-TALK-002',
      category: 'Research & Internships',
      title: 'Research Orientation, Internships & Global Lab Pathways',
      speaker: 'Er. Veerabagu S, Dr. Arumugam Kumar & Senior Alumni',
      format: 'Mentoring & Opportunity Desk',
      schedule: 'Ongoing (Local & International Institutes)',
      description: 'Showing practical pathways for CEG Physics M.Sc. & Ph.D. students to secure internships, research fellowships, and industry-academia collaborative projects.',
      link: 'https://lnkd.in/p/gy6yB67A',
      rsvpCount: 11,
      timestamp: '2026-12-04 07:05:00 IST'
    },
    {
      id: 'RH-TALK-003',
      category: 'Materials & Metallurgy Resource',
      title: 'Effects of Common Alloying Elements in Steel — Metallurgy & Materials Reference',
      speaker: 'Mr. R. Arumuga Kumar (1996–1998 M.Sc. Materials Science • TAFE Ltd)',
      format: 'Technical Reference Guide (LinkedIn)',
      schedule: 'Updated Dec 2026 • Materials Science & Metallurgy',
      description: 'Concise reference detailing how 12 common alloying elements (Carbon, Chromium, Cobalt, Molybdenum, Nickel, Phosphorus, Silicon, Sulfur, Tantalum, Titanium, Tungsten, and Vanadium) modify steel strength, hardness, hardenability, toughness, corrosion/heat resistance, and machinability.',
      link: ARUMUGA_METALLURGY_LINK,
      rsvpCount: 5,
      timestamp: '2026-12-14 10:25:00 IST'
    },
    {
      id: 'RH-TALK-004',
      category: 'Curriculum & Quantum Tech',
      title: 'Interdisciplinary Quantum Technology (QT) Programs & Reference Literature',
      speaker: 'Dr. K. Senthil Kumar & Dr. Raj (CEG Dept. of Physics)',
      format: 'Academic Discussion & Textbook Curation',
      schedule: 'Dec 2026 • Physics & Multidisciplinary Engineering',
      description: 'Addressing IISc Professor concern on motivating 2nd-year UG engineering & physics scholars in Quantum Technology vs AI. Physics Dept leading multidisciplinary QT course proposals & compiling standard reference books (Nielsen & Chuang, Griffiths, Preskill Notes, NPTEL).',
      link: 'https://aupa-alumni.pages.dev/#msc-physics',
      rsvpCount: 9,
      timestamp: '2026-12-14 11:45:00 IST'
    },
    {
      id: 'RH-TALK-005',
      category: 'Guest Lecture & Association Launch',
      title: 'Jan 2027 Special Guest Lecture, Physics Association Launch & Sunday Online AUPA Meet',
      speaker: 'Prof. Dr. R. Asokamani, HOD & Global/Regional Representatives (USA, UK, Hyderabad, Mumbai, Delhi, Bangalore)',
      format: 'Hybrid / Dept. Event & Online AUPA Coordination Meet',
      schedule: 'Last Week of Jan 2027 (Lecture) • Jan/Feb 2027 (Physics Association) • Upcoming Sunday Morning (Online)',
      description: 'Agreed with the HOD & Physics faculty to host a special guest lecture in the last week of Jan 2027 and launch the Physics Association on National Science Day (Feb 2027) — with Dr. A. Senthil Kumar suggesting Jan 2027 in case Chennai water shortage shortens the semester (HOD to decide). Regional coordinators: Dr. Sivanesan (USA), Dr. Abinaya (UK), Mr. Geasin Savio (Hyderabad), Dr. Gururaj (Mumbai), Prof. Sevi Murugavel (Delhi) & Dr. A. Uday Kumar (Bangalore).',
      link: 'https://aupa-alumni.pages.dev/#patron-update-dec2026',
      rsvpCount: 12,
      timestamp: '2026-12-21 12:00:00 IST'
    }
  ];

  const SEED_MENTORS = [
    {
      id: 'RH-MNT-001',
      name: 'AUPA CSIR-NET / JRF Coaching Panel',
      exam: 'CSIR-NET / JRF & GATE Physics',
      batch: 'Senior Alumni & CEG Faculty',
      availability: '2nd-Year M.Sc. Weekly Problem Clinics & Mock Tests',
      focus: 'Core Physics modules + fellowship readiness so M.Sc. graduates enter Ph.D. with assured stipends.',
      timestamp: '2026-12-04 07:00:00 IST'
    }
  ];

  const CSIR_SYLLABUS_TOPICS = [
    { id: 'csir-math', title: 'Mathematical Methods of Physics', sub: 'Vector calculus, matrices, complex analysis, ODE/PDE, Fourier/Laplace' },
    { id: 'csir-cm', title: 'Classical Mechanics', sub: 'Lagrangian, Hamiltonian, central force, canonical transformations, rigid body' },
    { id: 'csir-emt', title: 'Electromagnetic Theory', sub: 'Electrostatics, Maxwell equations, waveguides, radiation, Lorentz invariance' },
    { id: 'csir-qm', title: 'Quantum Mechanics', sub: 'Wave mechanics, angular momentum, perturbation theory, WKB, scattering' },
    { id: 'csir-stat', title: 'Thermodynamics & Statistical Physics', sub: 'Ensembles, Bose-Einstein & Fermi-Dirac, phase transitions, Ising model' },
    { id: 'csir-elec', title: 'Electronics & Experimental Methods', sub: 'Op-amps, digital logic, transducers, lock-in, error & data analysis' },
    { id: 'csir-amp', title: 'Atomic & Molecular Physics', sub: 'LS/JJ coupling, Zeeman/Stark, rotational-vibrational-Raman spectra, Lasers' },
    { id: 'csir-cmp', title: 'Condensed Matter Physics', sub: 'Crystal structure, XRD, band theory, semiconductors, superconductivity' },
    { id: 'csir-nuc', title: 'Nuclear & Particle Physics', sub: 'Shell model, decay kinematics, detectors, conservation laws, quarks' }
  ];

  const GATE_MATERIALS_PACK = {
    contributor: 'Mr. Sivakumar C',
    batch: '2018–2020 Batch • M.Sc. Materials Science',
    driveUrl: 'https://drive.google.com/drive/folders/10m_ekaw35Ybs1o-xzCCVX3zYJhEY6R4p',
    collections: [
      {
        title: 'Materials Science Reference Books',
        icon: 'fa-solid fa-cubes',
        items: 'V. Raghavan (Materials Science & Engineering), Callister Web Chapters, Concept Checkpoints & IR Solutions',
        url: 'https://drive.google.com/drive/folders/1g84iEfXht5l42KMj8umoa_R8uGsJoiay'
      },
      {
        title: 'Polymer Science & Plastics Textbooks',
        icon: 'fa-solid fa-flask-vial',
        items: 'Gowariker, Fred W. Billmeyer, Joel R. Fried, Anil Kumar & R. K. Gupta, Crawford & Martin + Viscoelasticity notes',
        url: 'https://drive.google.com/drive/folders/12hGQPtzXAI69_eCXo3WZDIxyGKxjdI3h'
      },
      {
        title: 'Combined Question Papers (till 2021) & Keys',
        icon: 'fa-solid fa-file-pdf',
        items: 'Materials Science, Polymer Science, Thermodynamics (TH), Engg. Maths (EM), General Aptitude (GA), Combined Keys & Wiley EM/GA Book',
        url: 'https://drive.google.com/drive/folders/1ygvFQaSKvwVvg6V-Uc7cGnW_VTQUFpIr'
      },
      {
        title: 'Polymer Test Series & Practice Notes',
        icon: 'fa-solid fa-clipboard-check',
        items: 'Full Syllabus Tests 01–03, Section & Target Tests, Rheological & Plastic Properties reference notes',
        url: 'https://drive.google.com/drive/folders/1xCD-Sod0RkuA-E8-NscalY_xCpgU5gxb'
      },
      {
        title: 'Official GATE Syllabi PDFs',
        icon: 'fa-solid fa-list-check',
        items: 'Materials Science, Polymer Science, Engineering Mathematics & General Aptitude syllabi',
        url: 'https://drive.google.com/drive/folders/1L0ocCi8IIma8zEniNf-GCPXv8bweP0hy'
      }
    ]
  };

  let activeTab = 'csr-stipend';

  function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    return String(text)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function toast(msg) {
    if (typeof window.showAppToast === 'function') {
      window.showAppToast(msg);
    } else {
      console.log('[AUPA Research Hub]', msg);
    }
  }

  function getSessionIdentity() {
    try {
      if (typeof window.getMobileAuthSession === 'function') {
        const s = window.getMobileAuthSession();
        if (s && s.name) {
          return {
            name: s.name,
            batch: s.batchDegree || s.degree || 'CEG Physics Alumni',
            alumnusId: s.alumnusId || ''
          };
        }
      }
    } catch (e) {}
    return { name: '', batch: '', alumnusId: '' };
  }

  function readJson(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      if (!raw) return fallback;
      const parsed = JSON.parse(raw);
      return parsed !== null && parsed !== undefined ? parsed : fallback;
    } catch (e) {
      return fallback;
    }
  }

  function writeJson(key, val) {
    try {
      localStorage.setItem(key, JSON.stringify(val));
    } catch (e) {}
  }

  function formatIstNow() {
    try {
      return new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata', hour12: false }) + ' IST';
    } catch (e) {
      return new Date().toISOString();
    }
  }

  function pushRecordToCloud(tag, category, target, title, payloadObj, roleName) {
    const nowMs = Date.now();
    const id = 'RH-' + nowMs + '-' + Math.random().toString(36).substring(2, 6).toUpperCase();
    const encoded = encodeURIComponent(JSON.stringify(payloadObj));
    const entry = {
      id: id,
      time: formatIstNow(),
      role: roleName || 'AUPA Member',
      category: category,
      target: target || 'Research & Scholar Hub',
      title: title,
      desc: `${tag} ${encoded}`,
      status: 'Verified Active'
    };

    try {
      if (typeof window.DAILY_LOG_MANAGER !== 'undefined') {
        const logs = window.DAILY_LOG_MANAGER.getLogs();
        logs.unshift(entry);
        window.DAILY_LOG_MANAGER.saveLogs(logs);
      }
    } catch (e) {}

    try {
      if (typeof window.AUPA_LIVE_SYNC_SYSTEM !== 'undefined' && typeof window.AUPA_LIVE_SYNC_SYSTEM.submitDailyLogToCloud === 'function') {
        window.AUPA_LIVE_SYNC_SYSTEM.submitDailyLogToCloud(entry);
      }
    } catch (e) {}

    return entry;
  }

  function mergeSyncedRecordsFromLogs() {
    if (typeof window.DAILY_LOG_MANAGER === 'undefined') return;
    let logs = [];
    try {
      logs = window.DAILY_LOG_MANAGER.getLogs() || [];
    } catch (e) {
      return;
    }

    const pledges = getPledges();
    const facilities = getFacilityLogs();
    const talks = getTalks();
    const mentors = getMentors();
    const rsvpDelta = {};

    let pledgesChanged = false;
    let facChanged = false;
    let talksChanged = false;
    let mentorsChanged = false;

    logs.forEach(log => {
      if (!log || typeof log.desc !== 'string') return;
      const d = log.desc.trim();
      const parsePayload = (prefix) => {
        try {
          return JSON.parse(decodeURIComponent(d.slice(prefix.length).trim()));
        } catch (e) {
          return null;
        }
      };

      if (d.startsWith('[AUPA_RH_PLEDGE]')) {
        const p = parsePayload('[AUPA_RH_PLEDGE]');
        if (p && p.id && !pledges.some(x => x.id === p.id)) {
          pledges.unshift(p);
          pledgesChanged = true;
        }
      } else if (d.startsWith('[AUPA_RH_FACILITY]')) {
        const f = parsePayload('[AUPA_RH_FACILITY]');
        if (f && f.id && !facilities.some(x => x.id === f.id)) {
          facilities.unshift(f);
          facChanged = true;
        }
      } else if (d.startsWith('[AUPA_RH_TALK]')) {
        const t = parsePayload('[AUPA_RH_TALK]');
        if (t && t.id && !talks.some(x => x.id === t.id)) {
          talks.unshift(t);
          talksChanged = true;
        }
      } else if (d.startsWith('[AUPA_RH_MENTOR]')) {
        const m = parsePayload('[AUPA_RH_MENTOR]');
        if (m && m.id && !mentors.some(x => x.id === m.id)) {
          mentors.unshift(m);
          mentorsChanged = true;
        }
      } else if (d.startsWith('[AUPA_RH_RSVP]')) {
        const r = parsePayload('[AUPA_RH_RSVP]');
        if (r && r.talkId) {
          rsvpDelta[r.talkId] = (rsvpDelta[r.talkId] || 0) + 1;
        }
      }
    });

    if (pledgesChanged) writeJson(STORAGE_KEYS.PLEDGES, pledges);
    if (facChanged) writeJson(STORAGE_KEYS.FACILITY_LOGS, facilities);
    if (talksChanged) writeJson(STORAGE_KEYS.TALKS, talks);
    if (mentorsChanged) writeJson(STORAGE_KEYS.MENTORS, mentors);

    // Apply synced RSVP counts conservatively if higher
    if (Object.keys(rsvpDelta).length > 0) {
      let updatedRsvp = false;
      talks.forEach(t => {
        const seedBase = (SEED_TALKS.find(s => s.id === t.id)?.rsvpCount) || 0;
        const targetMin = seedBase + (rsvpDelta[t.id] || 0);
        if ((t.rsvpCount || 0) < targetMin) {
          t.rsvpCount = targetMin;
          updatedRsvp = true;
        }
      });
      if (updatedRsvp) writeJson(STORAGE_KEYS.TALKS, talks);
    }
  }

  function getPledges() {
    const stored = readJson(STORAGE_KEYS.PLEDGES, null);
    if (Array.isArray(stored) && stored.length > 0) {
      let merged = [...stored];
      let added = false;
      SEED_PLEDGES.forEach(seed => {
        if (!merged.some(p => p && p.id === seed.id)) {
          if (seed.id === 'RH-PLEDGE-009' || seed.id === 'RH-PLEDGE-010' || seed.id === 'RH-PLEDGE-011' || seed.id === 'RH-PLEDGE-012') {
            merged.unshift(seed);
          } else {
            merged.push(seed);
          }
          added = true;
        }
      });
      if (added) writeJson(STORAGE_KEYS.PLEDGES, merged);
      return merged;
    }
    writeJson(STORAGE_KEYS.PLEDGES, SEED_PLEDGES);
    return [...SEED_PLEDGES];
  }

  function getFacilityLogs() {
    const stored = readJson(STORAGE_KEYS.FACILITY_LOGS, null);
    if (Array.isArray(stored) && stored.length > 0) return stored;
    writeJson(STORAGE_KEYS.FACILITY_LOGS, SEED_FACILITY_LOGS);
    return [...SEED_FACILITY_LOGS];
  }

  function getTalks() {
    const stored = readJson(STORAGE_KEYS.TALKS, null);
    if (Array.isArray(stored) && stored.length > 0) {
      let merged = [...stored];
      let added = false;
      SEED_TALKS.forEach(seed => {
        if (!merged.some(t => t && t.id === seed.id)) {
          merged.push(seed);
          added = true;
        }
      });
      if (added) writeJson(STORAGE_KEYS.TALKS, merged);
      return merged;
    }
    writeJson(STORAGE_KEYS.TALKS, SEED_TALKS);
    return [...SEED_TALKS];
  }

  function getMentors() {
    const stored = readJson(STORAGE_KEYS.MENTORS, null);
    if (Array.isArray(stored) && stored.length > 0) return stored;
    writeJson(STORAGE_KEYS.MENTORS, SEED_MENTORS);
    return [...SEED_MENTORS];
  }

  function buildWhatsAppShareText() {
    return (
      `🔬🎓 *New Feature on AUPA Alumni Portal: Dept. Research, Lectures & Scholar Support Hub!*\n\n` +
      `Following our valuable WhatsApp discussion with *Prof. Dr. R. Asokamani, Prof. A. Senthil Kumar, Dr. Raj, Prof. Ramasamy Jayavel, Mr. Veerabagu & Mr. Arumugam Kumar*, we have launched a dedicated interactive hub on AUPA:\n\n` +
      `✅ *Ph.D. Scholar Stipend, Books & Industry CSR Support Board* — Industry alumni can pledge CSR stipends, reference books & testing fee aid for non-stipendiary scholars\n` +
      `✅ *Shared Labs Directory & VC Representation Dossier* — Avail facilities at IITM, CSIR, Sathyabama & Madras Univ. + log external spend to build a formal VC case\n` +
      `✅ *DFT Lecture Series, Research Talks & Internships* — RSVP or volunteer for the exhaustive DFT series, research orientation talks & lab internships\n` +
      `✅ *2nd-Year M.Sc. CSIR-NET / JRF, GATE & Materials Prep* — Interactive syllabus tracker, *Mr. Sivakumar C (2018–2020)* GATE reference books & papers + *Mr. R. Arumuga Kumar (1996–1998)* Steel Alloying Elements Metallurgy Guide\n` +
      `✅ *Jobs & Careers Forwarding* — 1-click sharing of job ads for scholars & alumni\n\n` +
      `🔗 *Direct Link:*\n${PORTAL_URL}/#research-hub`
    );
  }

  function isUserTypingInsideHub() {
    const el = document.activeElement;
    if (!el) return false;
    const tag = el.tagName;
    if (tag !== 'INPUT' && tag !== 'TEXTAREA' && tag !== 'SELECT') return false;
    return !!el.closest('#research-hub');
  }

  function renderCsrStipendTab(pledges, endorsedMap, session) {
    const totalInr = pledges.reduce((acc, p) => acc + (Number(p.amountInr) || 0), 0);

    return `
      <div class="rh-context-banner">
        <strong><i class="fa-solid fa-hand-holding-heart"></i> Industry CSR, Books &amp; Non-Stipendiary Ph.D. Scholar Support:</strong>
        Addressing <strong>Dr. Raj's</strong> update (CMRG 2025 challenges &amp; over half of Ph.D. scholars working without stipends) and <strong>Prof. Senthil Kumar's</strong> guidance to channel alumni focus toward <strong>books/literature, scholar stipends &amp; mentoring</strong>—keeping university equipment maintenance strictly with the University.
      </div>

      <div class="rh-split-grid">
        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-plus-circle" style="color:#d97706;"></i> Pledge CSR / Stipend / Book Support</h3>
          </div>
          <form id="rh-pledge-form" onsubmit="AUPA_RESEARCH_SUPPORT_HUB.submitPledge(event)">
            <div class="rh-form-group">
              <label for="rh-pledge-type">Support Category *</label>
              <select id="rh-pledge-type" class="rh-form-control" required>
                <option value="Non-Stipendiary Ph.D. Scholar Aid">Non-Stipendiary Ph.D. Scholar Stipend Aid</option>
                <option value="Books & Literature Support">Dept. Books &amp; Literature Materials</option>
                <option value="External Lab Testing Fee Support">External Lab Testing Fee Aid (IITM/CSIR/MU)</option>
                <option value="Industry CSR / Collaborative R&D">Industry CSR / Collaborative R&amp;D Grant</option>
                <option value="M.Sc. Merit & Exam Prep Award">M.Sc. Merit / CSIR-NET Prep Support</option>
              </select>
            </div>
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-pledge-name">Your Name / Organization *</label>
                <input type="text" id="rh-pledge-name" class="rh-form-control" value="${escapeHtml(session.name)}" placeholder="e.g. Dr. Ramesh / ABC Tech CSR" required>
              </div>
              <div class="rh-form-group">
                <label for="rh-pledge-batch">Batch / Role</label>
                <input type="text" id="rh-pledge-batch" class="rh-form-control" value="${escapeHtml(session.batch)}" placeholder="e.g. 1998 M.Sc / Industry VP">
              </div>
            </div>
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-pledge-amount">Pledge Amount (INR, optional)</label>
                <input type="number" id="rh-pledge-amount" class="rh-form-control" min="0" step="500" placeholder="e.g. 25000">
              </div>
              <div class="rh-form-group">
                <label for="rh-pledge-inkind">Or In-Kind / Book / CSR Commitment</label>
                <input type="text" id="rh-pledge-inkind" class="rh-form-control" placeholder="e.g. 10 Solid State Books / 1 Stipend">
              </div>
            </div>
            <div class="rh-form-group">
              <label for="rh-pledge-notes">Details / Contact Note *</label>
              <textarea id="rh-pledge-notes" class="rh-form-control" rows="3" placeholder="How you'd like to support non-stipendiary scholars, books, or CSR collaboration..." required></textarea>
            </div>
            <div style="display:flex; flex-wrap:wrap; gap:0.6rem; align-items:center;">
              <button type="submit" class="btn-rh-primary"><i class="fa-solid fa-paper-plane"></i> Publish Pledge</button>
              <button type="button" class="btn-rh-mini" onclick="if(typeof navigateToSection==='function'){navigateToSection('donate');}else{location.hash='donate';}">
                <i class="fa-solid fa-bolt" style="color:#f59e0b;"></i> Instant UPI Donate
              </button>
            </div>
          </form>
        </div>

        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-list-check" style="color:#059669;"></i> Active CSR, Stipend &amp; Book Pledges</h3>
            <span class="rh-badge badge-emerald">${pledges.length} Initiatives • ₹${totalInr.toLocaleString('en-IN')} Pledged</span>
          </div>
          <div class="rh-feed-list">
            ${pledges.map(p => {
              const endorsed = Boolean(endorsedMap[p.id]);
              return `
                <article class="rh-item-card">
                  <div class="rh-item-top">
                    <span class="rh-badge badge-amber"><i class="fa-solid fa-award"></i> ${escapeHtml(p.type)}</span>
                    <span style="font-size:0.74rem; color:#64748b;">${escapeHtml(p.timestamp || '')}</span>
                  </div>
                  <h4 class="rh-item-title">${escapeHtml(p.contributor)}</h4>
                  <div class="rh-item-meta">
                    ${p.batchOrg ? `<span><i class="fa-solid fa-id-badge"></i> ${escapeHtml(p.batchOrg)}</span>` : ''}
                    ${Number(p.amountInr) > 0 ? `<span style="color:#047857; font-weight:700;"><i class="fa-solid fa-indian-rupee-sign"></i> ${Number(p.amountInr).toLocaleString('en-IN')}</span>` : ''}
                    ${p.inKind ? `<span><i class="fa-solid fa-book"></i> ${escapeHtml(p.inKind)}</span>` : ''}
                  </div>
                  <p class="rh-item-desc">${escapeHtml(p.notes)}</p>
                  <div class="rh-item-actions">
                    <button type="button" class="btn-rh-mini ${endorsed ? 'is-active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.endorseItem('${escapeHtml(p.id)}')">
                      <i class="fa-solid fa-hands-clapping"></i> Endorse (${p.endorsements || 0})
                    </button>
                    ${p.url ? `<a href="${escapeHtml(p.url)}" target="_blank" rel="noopener noreferrer" class="btn-rh-mini">${String(p.url).includes('linkedin.com') ? '<i class="fa-brands fa-linkedin" style="color:#0a66c2;"></i> Open LinkedIn Guide' : '<i class="fa-brands fa-google-drive" style="color:#0284c7;"></i> Open Drive Material'}</a>` : ''}
                    <button type="button" class="btn-rh-mini" onclick="AUPA_RESEARCH_SUPPORT_HUB.shareItemWhatsApp('pledge', '${escapeHtml(p.id)}')">
                      <i class="fa-brands fa-whatsapp" style="color:#16a34a;"></i> Share
                    </button>
                  </div>
                </article>
              `;
            }).join('')}
          </div>
        </div>
      </div>
    `;
  }

  function renderFacilitiesTab(facLogs, session) {
    const expLogs = facLogs.filter(f => f.mode !== 'offer');
    const offerLogs = facLogs.filter(f => f.mode === 'offer');
    const totalSpend = expLogs.reduce((acc, f) => acc + (Number(f.costInr) || 0), 0);
    const totalSamples = expLogs.reduce((acc, f) => acc + (Number(f.samples) || 0), 0);

    return `
      <div class="rh-context-banner theme-teal">
        <strong><i class="fa-solid fa-microscope"></i> Shared Research Facilities &amp; Formal VC Representation Dossier:</strong>
        As suggested by <strong>Prof. Senthil Kumar</strong>, researchers can utilize affordable facilities at <strong>IITM, Sathyabama Univ., Madras Univ., and CSIR labs</strong>. Logging external lab expenses here builds quantitative evidence to represent the Department's needs in a formal meeting with the <strong>Vice-Chancellor</strong>, while alumni can also offer collaborative lab access (supporting <strong>Dr. Raj's</strong> outreach).
      </div>

      <div class="rh-vc-dossier">
        <div style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:0.75rem;">
          <div>
            <div style="font-size:0.75rem; text-transform:uppercase; letter-spacing:0.05em; color:#38bdf8; font-weight:800;">
              <i class="fa-solid fa-landmark"></i> Formal VC / University Representation Evidence Dossier
            </div>
            <h3 style="margin:2px 0 0 0; font-size:1.05rem; color:#ffffff;">External Characterization Expenditure &amp; Collaborative Lab Tracker</h3>
          </div>
          <button type="button" class="btn-rh-mini" style="background:#fbbf24; border-color:#fbbf24; color:#0f172a;" onclick="AUPA_RESEARCH_SUPPORT_HUB.copyVcDossier()">
            <i class="fa-solid fa-copy"></i> Copy VC Representation Summary
          </button>
        </div>
        <div class="rh-vc-stats-row">
          <div class="rh-vc-stat-box">
            <small>Logged External Spend</small>
            <strong>₹${totalSpend.toLocaleString('en-IN')}</strong>
          </div>
          <div class="rh-vc-stat-box">
            <small>External Samples Tested</small>
            <strong>${totalSamples} Samples</strong>
          </div>
          <div class="rh-vc-stat-box">
            <small>Alumni Lab Offers + Partner Hubs</small>
            <strong>${PARTNER_LABS.length + offerLogs.length} Active</strong>
          </div>
        </div>
      </div>

      <h3 style="margin:0 0 0.85rem 0; font-size:1rem; font-weight:800; color:#0f172a;">
        <i class="fa-solid fa-building-columns" style="color:#0891b2;"></i> Neighboring &amp; National Research Facilities
      </h3>
      <div class="rh-facilities-grid">
        ${PARTNER_LABS.map(lab => `
          <article class="rh-facility-card">
            <div>
              <span class="rh-badge badge-teal" style="margin-bottom:0.45rem;">${escapeHtml(lab.type)}</span>
              <h4>${escapeHtml(lab.name)}</h4>
              <div style="font-size:0.76rem; color:#64748b; margin:0.25rem 0 0.5rem 0;">
                <i class="fa-solid fa-location-dot"></i> ${escapeHtml(lab.city)}
              </div>
              <div class="rh-tags-wrap" style="margin-bottom:0.5rem;">
                ${lab.instruments.map(inst => `<span class="rh-tag">${escapeHtml(inst)}</span>`).join('')}
              </div>
              <p style="margin:0; font-size:0.8rem; color:#334155; line-height:1.45;">${escapeHtml(lab.note)}</p>
            </div>
            <div style="margin-top:0.45rem;">
              <a href="${lab.url}" target="_blank" rel="noopener noreferrer" class="btn-rh-mini">
                <span>Portal / Info</span> <i class="fa-solid fa-arrow-up-right-from-square"></i>
              </a>
            </div>
          </article>
        `).join('')}
      </div>

      <div class="rh-split-grid">
        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-file-invoice-dollar" style="color:#0891b2;"></i> Log External Spend or Offer Lab Access</h3>
          </div>
          <form id="rh-facility-form" onsubmit="AUPA_RESEARCH_SUPPORT_HUB.submitFacilityLog(event)">
            <div class="rh-form-group">
              <label for="rh-fac-mode">Entry Type *</label>
              <select id="rh-fac-mode" class="rh-form-control" required>
                <option value="expenditure">Log External Facility Usage / Cost (for VC Dossier)</option>
                <option value="offer">Offer Collaborative Lab / Industry Facility Access</option>
              </select>
            </div>
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-fac-instrument">Instrument / Facility *</label>
                <input type="text" id="rh-fac-instrument" class="rh-form-control" placeholder="e.g. HR-XRD / SEM / VSM / XPS" required>
              </div>
              <div class="rh-form-group">
                <label for="rh-fac-institute">Host Institute / Lab *</label>
                <input type="text" id="rh-fac-institute" class="rh-form-control" placeholder="e.g. IITM SAIF / Sathyabama / CSIR" required>
              </div>
            </div>
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-fac-cost">Cost (INR) — 0 if Free/Collab</label>
                <input type="number" id="rh-fac-cost" class="rh-form-control" min="0" value="0">
              </div>
              <div class="rh-form-group">
                <label for="rh-fac-samples">Samples / Slots</label>
                <input type="number" id="rh-fac-samples" class="rh-form-control" min="1" value="1">
              </div>
            </div>
            <div class="rh-form-group">
              <label for="rh-fac-by">Logged / Offered By *</label>
              <input type="text" id="rh-fac-by" class="rh-form-control" value="${escapeHtml(session.name)}" placeholder="Scholar / Faculty / Alumni Name" required>
            </div>
            <div class="rh-form-group">
              <label for="rh-fac-notes">Notes / Collaboration Terms *</label>
              <textarea id="rh-fac-notes" class="rh-form-control" rows="2" placeholder="Sample details, turnaround, or how CEG scholars can book..." required></textarea>
            </div>
            <button type="submit" class="btn-rh-primary"><i class="fa-solid fa-plus"></i> Save Entry &amp; Sync</button>
          </form>
        </div>

        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-clipboard-list" style="color:#1e3a8a;"></i> External Usage Log &amp; Alumni Lab Offers</h3>
          </div>
          <div class="rh-feed-list">
            ${facLogs.map(f => `
              <article class="rh-item-card">
                <div class="rh-item-top">
                  <span class="rh-badge ${f.mode === 'offer' ? 'badge-emerald' : 'badge-teal'}">
                    ${f.mode === 'offer' ? '🤝 Collaborative Lab Offer' : '🧾 External Usage Log'}
                  </span>
                  <span style="font-size:0.74rem; color:#64748b;">${escapeHtml(f.timestamp || '')}</span>
                </div>
                <h4 class="rh-item-title">${escapeHtml(f.instrument)} — ${escapeHtml(f.institute)}</h4>
                <div class="rh-item-meta">
                  <span><i class="fa-solid fa-user"></i> ${escapeHtml(f.loggedBy)}</span>
                  ${Number(f.costInr) > 0 ? `<span style="color:#b45309; font-weight:700;"><i class="fa-solid fa-indian-rupee-sign"></i> ${Number(f.costInr).toLocaleString('en-IN')}</span>` : ''}
                  <span><i class="fa-solid fa-vial"></i> ${Number(f.samples) || 1} sample(s)/slot(s)</span>
                </div>
                <p class="rh-item-desc">${escapeHtml(f.notes)}</p>
              </article>
            `).join('')}
          </div>
        </div>
      </div>
    `;
  }

  function renderLecturesTab(talks, rsvpMap, session) {
    return `
      <div class="rh-context-banner theme-indigo">
        <strong><i class="fa-solid fa-chalkboard-user"></i> DFT Lecture Series, Research Orientation &amp; Internships:</strong>
        Celebrating <strong>Dr. Asokamani's</strong> welcome of the <strong>exhaustive DFT Lecture Series</strong>, <strong>Prof. Senthil Kumar's</strong> call for motivating research orientation talks &amp; local/international internships (initiated by <strong>Veerabagu &amp; Arumugam Kumar</strong>), and <strong>Prof. Ramasamy Jayavel's</strong> research updates.
      </div>

      <div class="rh-split-grid">
        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-microphone-lines" style="color:#4f46e5;"></i> Volunteer a Lecture or Post Internship</h3>
          </div>
          <form id="rh-talk-form" onsubmit="AUPA_RESEARCH_SUPPORT_HUB.submitTalk(event)">
            <div class="rh-form-group">
              <label for="rh-talk-category">Opportunity Type *</label>
              <select id="rh-talk-category" class="rh-form-control" required>
                <option value="Lecture Series">DFT / Physics Lecture Series</option>
                <option value="Research Orientation">Motivating Research Orientation Talk</option>
                <option value="Internship / Research">Internship / Research Opportunity (Local or Intl.)</option>
                <option value="Special Event / Symposium">Special Event / Industry-Academia Seminar</option>
              </select>
            </div>
            <div class="rh-form-group">
              <label for="rh-talk-title">Topic / Opportunity Title *</label>
              <input type="text" id="rh-talk-title" class="rh-form-control" placeholder="e.g. Hands-on Quantum ESPRESSO DFT Workshop / Summer Internship" required>
            </div>
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-talk-speaker">Speaker / Host Alumnus *</label>
                <input type="text" id="rh-talk-speaker" class="rh-form-control" value="${escapeHtml(session.name)}" placeholder="Name & Institution" required>
              </div>
              <div class="rh-form-group">
                <label for="rh-talk-schedule">Proposed Month / Mode</label>
                <input type="text" id="rh-talk-schedule" class="rh-form-control" placeholder="e.g. Jan 2027 • Online / CEG">
              </div>
            </div>
            <div class="rh-form-group">
              <label for="rh-talk-link">Reference / LinkedIn / Registration Link (optional)</label>
              <input type="url" id="rh-talk-link" class="rh-form-control" placeholder="https://...">
            </div>
            <div class="rh-form-group">
              <label for="rh-talk-desc">Abstract / Eligibility / Details *</label>
              <textarea id="rh-talk-desc" class="rh-form-control" rows="3" placeholder="Brief outline for M.Sc. students, Ph.D. scholars, and faculty..." required></textarea>
            </div>
            <button type="submit" class="btn-rh-primary"><i class="fa-solid fa-paper-plane"></i> Publish Talk / Opportunity</button>
          </form>
        </div>

        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-calendar-check" style="color:#4f46e5;"></i> Upcoming Series, Talks &amp; Research Paths</h3>
            <span class="rh-badge badge-indigo">${talks.length} Active</span>
          </div>
          <div class="rh-feed-list">
            ${talks.map(t => {
              const rsvped = Boolean(rsvpMap[t.id]);
              return `
                <article class="rh-item-card">
                  <div class="rh-item-top">
                    <span class="rh-badge badge-indigo"><i class="fa-solid fa-atom"></i> ${escapeHtml(t.category)}</span>
                    <span style="font-size:0.74rem; color:#64748b;">${escapeHtml(t.schedule || t.format || '')}</span>
                  </div>
                  <h4 class="rh-item-title">${escapeHtml(t.title)}</h4>
                  <div class="rh-item-meta">
                    <span><i class="fa-solid fa-user-tie"></i> ${escapeHtml(t.speaker)}</span>
                    ${t.format ? `<span><i class="fa-solid fa-video"></i> ${escapeHtml(t.format)}</span>` : ''}
                  </div>
                  <p class="rh-item-desc">${escapeHtml(t.description)}</p>
                  <div class="rh-item-actions">
                    <button type="button" class="btn-rh-mini ${rsvped ? 'is-active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.rsvpTalk('${escapeHtml(t.id)}')">
                      <i class="fa-solid ${rsvped ? 'fa-circle-check' : 'fa-hand-point-up'}"></i>
                      ${rsvped ? 'Interested / Registered' : 'Register Interest'} (${t.rsvpCount || 0})
                    </button>
                    ${t.link ? `<a href="${escapeHtml(t.link)}" target="_blank" rel="noopener noreferrer" class="btn-rh-mini"><i class="fa-solid fa-link"></i> Open Reference</a>` : ''}
                    <button type="button" class="btn-rh-mini" onclick="AUPA_RESEARCH_SUPPORT_HUB.shareItemWhatsApp('talk', '${escapeHtml(t.id)}')">
                      <i class="fa-brands fa-whatsapp" style="color:#16a34a;"></i> Share
                    </button>
                  </div>
                </article>
              `;
            }).join('')}
          </div>
        </div>
      </div>
    `;
  }

  function renderCsirNetTab(mentors, syllabusMap, session) {
    const doneCount = CSIR_SYLLABUS_TOPICS.filter(t => Boolean(syllabusMap[t.id])).length;
    const pct = Math.round((doneCount / CSIR_SYLLABUS_TOPICS.length) * 100);

    return `
      <div class="rh-context-banner theme-emerald">
        <strong><i class="fa-solid fa-graduation-cap"></i> 2nd-Year M.Sc. CSIR-NET / JRF Stipend Readiness Advisory:</strong>
        Reinforcing <strong>Prof. Senthil Kumar's</strong> vital point: <em>"It will be terrible for scholars working without stipends. Train them well in their 2nd year M.Sc. for CSIR-NET and other competitive exams that will secure them stipends."</em>
      </div>

      <div class="rh-card" style="margin-bottom:1.35rem;">
        <div class="rh-card-header">
          <h3 class="rh-card-title"><i class="fa-solid fa-bullseye" style="color:#059669;"></i> 2nd-Year M.Sc. CSIR-NET / GATE Core Physics Prep Tracker</h3>
          <span class="rh-badge badge-emerald">${doneCount} / ${CSIR_SYLLABUS_TOPICS.length} Units Mastered (${pct}%)</span>
        </div>
        <div style="width:100%; height:8px; background:#e2e8f0; border-radius:999px; overflow:hidden; margin-bottom:1rem;">
          <div style="width:${pct}%; height:100%; background:linear-gradient(90deg, #059669, #10b981); transition:width 0.25s ease;"></div>
        </div>
        <div class="rh-syllabus-grid">
          ${CSIR_SYLLABUS_TOPICS.map(topic => {
            const checked = Boolean(syllabusMap[topic.id]);
            return `
              <label class="rh-topic-check ${checked ? 'is-done' : ''}">
                <input type="checkbox" ${checked ? 'checked' : ''} onchange="AUPA_RESEARCH_SUPPORT_HUB.toggleSyllabusTopic('${topic.id}', this.checked)">
                <div>
                  <div style="font-size:0.84rem; font-weight:700; color:#0f172a;">${escapeHtml(topic.title)}</div>
                  <div style="font-size:0.74rem; color:#475569; margin-top:2px;">${escapeHtml(topic.sub)}</div>
                </div>
              </label>
            `;
          }).join('')}
        </div>
        <div style="display:flex; flex-wrap:wrap; gap:0.55rem; align-items:center;">
          <a href="https://csirhrdg.res.in/" target="_blank" rel="noopener noreferrer" class="btn-rh-mini"><i class="fa-solid fa-globe"></i> CSIR HRDG Official</a>
          <a href="https://nptel.ac.in/" target="_blank" rel="noopener noreferrer" class="btn-rh-mini"><i class="fa-solid fa-video"></i> NPTEL Physics Lectures</a>
          <a href="https://www.feynmanlectures.caltech.edu/" target="_blank" rel="noopener noreferrer" class="btn-rh-mini"><i class="fa-solid fa-book"></i> Feynman Lectures</a>
          <button type="button" class="btn-rh-mini" onclick="if(typeof showSingleSection==='function'){showSingleSection('library');}else{location.hash='library';}">
            <i class="fa-solid fa-book-open-reader" style="color:#4f46e5;"></i> Open All 26 Free Libraries
          </button>
        </div>
      </div>

      <div class="rh-card rh-gate-pack-card" style="margin-bottom:1.35rem;">
        <div class="rh-card-header">
          <div>
            <span class="rh-badge badge-amber" style="margin-bottom:0.35rem;"><i class="fa-solid fa-folder-open"></i> Alumni-Contributed GATE Material Repository</span>
            <h3 class="rh-card-title"><i class="fa-brands fa-google-drive" style="color:#0284c7;"></i> GATE Exam Reference Books &amp; Combined Question Papers (till 2021)</h3>
          </div>
          <span class="rh-badge badge-emerald"><i class="fa-solid fa-user-graduate"></i> Shared by ${escapeHtml(GATE_MATERIALS_PACK.contributor)} (${escapeHtml(GATE_MATERIALS_PACK.batch)})</span>
        </div>
        <p style="margin:0 0 0.9rem 0; font-size:0.86rem; color:#334155; line-height:1.55;">
          Kindly shared in the AUPA WhatsApp group by <strong>${escapeHtml(GATE_MATERIALS_PACK.contributor)}</strong> (2018–2020 M.Sc. Materials Science) from his personal GATE preparation archive — covering standard <strong>Materials Science &amp; Polymer Science reference textbooks</strong>, <strong>combined previous GATE question papers &amp; answer keys (till 2021)</strong>, <strong>test series</strong>, and <strong>official syllabi</strong>.
        </p>
        <div class="rh-gate-grid">
          ${GATE_MATERIALS_PACK.collections.map(col => `
            <a href="${escapeHtml(col.url)}" target="_blank" rel="noopener noreferrer" class="rh-gate-subcard">
              <div class="rh-gate-subcard-head">
                <span><i class="${escapeHtml(col.icon)}"></i> ${escapeHtml(col.title)}</span>
                <i class="fa-solid fa-arrow-up-right-from-square" style="font-size:0.75rem; opacity:0.75;"></i>
              </div>
              <p>${escapeHtml(col.items)}</p>
            </a>
          `).join('')}
        </div>
        <div style="display:flex; flex-wrap:wrap; gap:0.6rem; align-items:center; margin-top:0.95rem;">
          <a href="${escapeHtml(GATE_MATERIALS_PACK.driveUrl)}" target="_blank" rel="noopener noreferrer" class="btn-rh-primary">
            <i class="fa-brands fa-google-drive"></i> Open Full GATE Google Drive Folder
          </a>
          <button type="button" class="btn-rh-whatsapp" onclick="AUPA_RESEARCH_SUPPORT_HUB.shareGatePackWhatsApp()">
            <i class="fa-brands fa-whatsapp"></i> Share GATE Pack on WhatsApp
          </button>
        </div>
      </div>

      <div class="rh-split-grid">
        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-user-graduate" style="color:#059669;"></i> Volunteer as CSIR-NET / GATE / JEST Mentor</h3>
          </div>
          <form id="rh-mentor-form" onsubmit="AUPA_RESEARCH_SUPPORT_HUB.submitMentor(event)">
            <div class="rh-form-row-2">
              <div class="rh-form-group">
                <label for="rh-mentor-name">Your Name *</label>
                <input type="text" id="rh-mentor-name" class="rh-form-control" value="${escapeHtml(session.name)}" placeholder="e.g. Dr. Karthik / JRF Alumnus" required>
              </div>
              <div class="rh-form-group">
                <label for="rh-mentor-batch">Batch / Current Affiliation</label>
                <input type="text" id="rh-mentor-batch" class="rh-form-control" value="${escapeHtml(session.batch)}" placeholder="e.g. 2018 M.Sc • IITM Ph.D.">
              </div>
            </div>
            <div class="rh-form-group">
              <label for="rh-mentor-exam">Exam Track Qualified / Guiding *</label>
              <select id="rh-mentor-exam" class="rh-form-control" required>
                <option value="CSIR-NET / JRF Physics">CSIR-NET / JRF Physics</option>
                <option value="GATE Physics">GATE Physics</option>
                <option value="JEST / TIFR / BARC OCES">JEST / TIFR / BARC OCES</option>
                <option value="Mock Tests & Problem Solving Clinic">Mock Tests &amp; Problem-Solving Clinic</option>
              </select>
            </div>
            <div class="rh-form-group">
              <label for="rh-mentor-avail">Availability / Format *</label>
              <input type="text" id="rh-mentor-avail" class="rh-form-control" placeholder="e.g. Weekend 1-hr Quantum / EMT problem clinic" required>
            </div>
            <div class="rh-form-group">
              <label for="rh-mentor-focus">Guidance Notes *</label>
              <textarea id="rh-mentor-focus" class="rh-form-control" rows="2" placeholder="Tips, subject specialization, or study group link..." required></textarea>
            </div>
            <button type="submit" class="btn-rh-primary"><i class="fa-solid fa-handshake-angle"></i> Join Coaching Roster</button>
          </form>
        </div>

        <div class="rh-card">
          <div class="rh-card-header">
            <h3 class="rh-card-title"><i class="fa-solid fa-users-rectangle" style="color:#059669;"></i> Active Alumni Exam Coaching Roster</h3>
            <span class="rh-badge badge-emerald">${mentors.length} Mentors</span>
          </div>
          <div class="rh-feed-list">
            ${mentors.map(m => `
              <article class="rh-item-card">
                <div class="rh-item-top">
                  <span class="rh-badge badge-emerald">${escapeHtml(m.exam)}</span>
                  <span style="font-size:0.74rem; color:#64748b;">${escapeHtml(m.timestamp || '')}</span>
                </div>
                <h4 class="rh-item-title">${escapeHtml(m.name)}</h4>
                <div class="rh-item-meta">
                  ${m.batch ? `<span><i class="fa-solid fa-graduation-cap"></i> ${escapeHtml(m.batch)}</span>` : ''}
                  <span><i class="fa-solid fa-clock"></i> ${escapeHtml(m.availability)}</span>
                </div>
                <p class="rh-item-desc">${escapeHtml(m.focus)}</p>
              </article>
            `).join('')}
          </div>
        </div>
      </div>
    `;
  }

  function render() {
    const root = document.getElementById('research-hub-root');
    if (!root) return;

    mergeSyncedRecordsFromLogs();

    const pledges = getPledges();
    const facLogs = getFacilityLogs();
    const talks = getTalks();
    const mentors = getMentors();
    const rsvpMap = readJson(STORAGE_KEYS.RSVPS, {});
    const syllabusMap = readJson(STORAGE_KEYS.SYLLABUS, {});
    const endorsedMap = readJson(STORAGE_KEYS.ENDORSED, {});
    const session = getSessionIdentity();

    const totalInr = pledges.reduce((acc, p) => acc + (Number(p.amountInr) || 0), 0);
    const totalFacSpend = facLogs.filter(f => f.mode !== 'offer').reduce((acc, f) => acc + (Number(f.costInr) || 0), 0);

    let tabBodyHtml = '';
    if (activeTab === 'csr-stipend') {
      tabBodyHtml = renderCsrStipendTab(pledges, endorsedMap, session);
    } else if (activeTab === 'facilities') {
      tabBodyHtml = renderFacilitiesTab(facLogs, session);
    } else if (activeTab === 'lectures') {
      tabBodyHtml = renderLecturesTab(talks, rsvpMap, session);
    } else {
      tabBodyHtml = renderCsirNetTab(mentors, syllabusMap, session);
    }

    root.innerHTML = `
      <div class="rh-hero-toolbar">
        <div class="rh-toolbar-stats">
          <span class="rh-stat-pill pill-amber"><i class="fa-solid fa-hand-holding-heart"></i> ${pledges.length} CSR/Book Pledges ${totalInr > 0 ? `(₹${totalInr.toLocaleString('en-IN')})` : ''}</span>
          <span class="rh-stat-pill pill-teal"><i class="fa-solid fa-microscope"></i> ${PARTNER_LABS.length} Partner Labs • ₹${totalFacSpend.toLocaleString('en-IN')} Logged</span>
          <span class="rh-stat-pill pill-indigo"><i class="fa-solid fa-chalkboard-user"></i> ${talks.length} Lecture &amp; Internship Tracks</span>
          <span class="rh-stat-pill pill-emerald"><i class="fa-solid fa-award"></i> ${mentors.length} CSIR-NET Coaching Roster</span>
        </div>
        <div class="rh-toolbar-actions">
          <button type="button" class="btn-rh-whatsapp" onclick="AUPA_RESEARCH_SUPPORT_HUB.shareHubWhatsApp()">
            <i class="fa-brands fa-whatsapp"></i> Share Hub on WhatsApp
          </button>
          <button type="button" class="btn-rh-copy" onclick="AUPA_RESEARCH_SUPPORT_HUB.copyWhatsAppAnnouncement()">
            <i class="fa-solid fa-copy"></i> Copy WhatsApp Post
          </button>
        </div>
      </div>

      <div class="rh-tabs-bar" role="tablist">
        <button type="button" class="rh-tab-btn ${activeTab === 'csr-stipend' ? 'active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.setTab('csr-stipend')">
          <div class="rh-tab-icon"><i class="fa-solid fa-hand-holding-dollar"></i></div>
          <div class="rh-tab-label">
            <span class="rh-tab-title">Ph.D. Stipends, CSR &amp; Books</span>
            <span class="rh-tab-sub">Non-stipendiary aid &amp; literature</span>
          </div>
        </button>

        <button type="button" class="rh-tab-btn ${activeTab === 'facilities' ? 'active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.setTab('facilities')">
          <div class="rh-tab-icon"><i class="fa-solid fa-microscope"></i></div>
          <div class="rh-tab-label">
            <span class="rh-tab-title">Shared Labs &amp; VC Dossier</span>
            <span class="rh-tab-sub">IITM, CSIR, Sathyabama, Madras Univ.</span>
          </div>
        </button>

        <button type="button" class="rh-tab-btn ${activeTab === 'lectures' ? 'active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.setTab('lectures')">
          <div class="rh-tab-icon"><i class="fa-solid fa-atom"></i></div>
          <div class="rh-tab-label">
            <span class="rh-tab-title">DFT Lectures &amp; Internships</span>
            <span class="rh-tab-sub">Talks, research orientation &amp; labs</span>
          </div>
        </button>

        <button type="button" class="rh-tab-btn ${activeTab === 'csir-net' ? 'active' : ''}" onclick="AUPA_RESEARCH_SUPPORT_HUB.setTab('csir-net')">
          <div class="rh-tab-icon"><i class="fa-solid fa-graduation-cap"></i></div>
          <div class="rh-tab-label">
            <span class="rh-tab-title">2nd-Yr M.Sc. CSIR-NET Prep</span>
            <span class="rh-tab-sub">Stipend readiness &amp; alumni mentors</span>
          </div>
        </button>
      </div>

      <div class="rh-tab-panel">
        ${tabBodyHtml}
      </div>

      <div class="rh-jobs-bridge">
        <div>
          <strong style="color:#1e3a8a; font-size:0.95rem;"><i class="fa-solid fa-briefcase"></i> Forwarding Job Advertisements for Scholars &amp; Alumni</strong>
          <p style="margin:3px 0 0 0; font-size:0.84rem; color:#334155;">
            Honoring Patron <strong>Prof. Dr. R. Asokamani's</strong> request to forward job openings widely — view, upload flyers, and share directly with peers.
          </p>
        </div>
        <div style="display:flex; gap:0.55rem; flex-wrap:wrap;">
          <button type="button" class="btn-rh-primary" onclick="if(typeof showSingleSection==='function'){showSingleSection('jobs');}else{location.hash='jobs';}">
            <i class="fa-solid fa-briefcase"></i> Open Jobs &amp; Careers Hub
          </button>
          <button type="button" class="btn-rh-copy" onclick="if(typeof openCommunityDiscussionsFeed==='function'){openCommunityDiscussionsFeed(event);}else{location.hash='community-discussions-feed';}">
            <i class="fa-solid fa-comments"></i> Community Discussions
          </button>
        </div>
      </div>
    `;
  }

  window.AUPA_RESEARCH_SUPPORT_HUB = {
    init: function () {
      const hash = window.location.hash || '';
      if (hash.includes('tab=')) {
        const match = hash.match(/tab=([a-z0-9-]+)/i);
        if (match && ['csr-stipend', 'facilities', 'lectures', 'csir-net'].includes(match[1])) {
          activeTab = match[1];
        }
      }
      render();
    },

    refreshFromLogs: function () {
      if (isUserTypingInsideHub()) return;
      render();
    },

    setTab: function (tabId) {
      if (!['csr-stipend', 'facilities', 'lectures', 'csir-net'].includes(tabId)) return;
      activeTab = tabId;
      render();
    },

    submitPledge: function (e) {
      e.preventDefault();
      const type = document.getElementById('rh-pledge-type').value;
      const contributor = document.getElementById('rh-pledge-name').value.trim();
      const batchOrg = document.getElementById('rh-pledge-batch').value.trim();
      const amountInr = Number(document.getElementById('rh-pledge-amount').value || 0);
      const inKind = document.getElementById('rh-pledge-inkind').value.trim();
      const notes = document.getElementById('rh-pledge-notes').value.trim();
      if (!contributor || !notes) {
        toast('⚠️ Please fill in your name/organization and pledge details.');
        return;
      }

      const newPledge = {
        id: 'RH-PLEDGE-' + Date.now(),
        type,
        contributor,
        batchOrg,
        amountInr,
        inKind,
        notes,
        timestamp: formatIstNow(),
        endorsements: 1
      };

      const list = getPledges();
      list.unshift(newPledge);
      writeJson(STORAGE_KEYS.PLEDGES, list);
      pushRecordToCloud('[AUPA_RH_PLEDGE]', 'Research Support Pledge', type, 'CSR / Scholar Support Pledge', newPledge, contributor);
      toast('✅ Thank you! Your CSR / Scholar / Book support pledge has been published.');
      render();
    },

    endorseItem: function (id) {
      const endorsed = readJson(STORAGE_KEYS.ENDORSED, {});
      if (endorsed[id]) {
        toast('ℹ️ You already endorsed this initiative.');
        return;
      }
      const list = getPledges();
      const item = list.find(p => p.id === id);
      if (!item) return;
      item.endorsements = (item.endorsements || 0) + 1;
      endorsed[id] = true;
      writeJson(STORAGE_KEYS.PLEDGES, list);
      writeJson(STORAGE_KEYS.ENDORSED, endorsed);
      toast('👏 Endorsed! Thank you for supporting this initiative.');
      render();
    },

    submitFacilityLog: function (e) {
      e.preventDefault();
      const mode = document.getElementById('rh-fac-mode').value;
      const instrument = document.getElementById('rh-fac-instrument').value.trim();
      const institute = document.getElementById('rh-fac-institute').value.trim();
      const costInr = Number(document.getElementById('rh-fac-cost').value || 0);
      const samples = Number(document.getElementById('rh-fac-samples').value || 1);
      const loggedBy = document.getElementById('rh-fac-by').value.trim();
      const notes = document.getElementById('rh-fac-notes').value.trim();
      if (!instrument || !institute || !loggedBy || !notes) {
        toast('⚠️ Please complete the required facility fields.');
        return;
      }

      const entry = {
        id: 'RH-FAC-' + Date.now(),
        mode,
        instrument,
        institute,
        costInr,
        samples,
        loggedBy,
        notes,
        timestamp: formatIstNow()
      };

      const list = getFacilityLogs();
      list.unshift(entry);
      writeJson(STORAGE_KEYS.FACILITY_LOGS, list);
      pushRecordToCloud('[AUPA_RH_FACILITY]', 'Shared Research Facility', institute, instrument, entry, loggedBy);
      toast('✅ Facility entry recorded and added to the VC Dossier.');
      render();
    },

    copyVcDossier: function () {
      const facLogs = getFacilityLogs();
      const expLogs = facLogs.filter(f => f.mode !== 'offer');
      const totalSpend = expLogs.reduce((acc, f) => acc + (Number(f.costInr) || 0), 0);
      const totalSamples = expLogs.reduce((acc, f) => acc + (Number(f.samples) || 0), 0);
      const lines = expLogs.slice(0, 12).map((f, idx) =>
        `${idx + 1}. ${f.instrument} @ ${f.institute} — ₹${Number(f.costInr || 0).toLocaleString('en-IN')} (${f.samples || 1} samples) [${f.loggedBy}]`
      ).join('\n');

      const report =
        `AUPA & Dept. of Physics, CEG Anna University — Formal VC Representation Dossier\n` +
        `============================================================================\n` +
        `Total Logged External Characterization Spend: ₹${totalSpend.toLocaleString('en-IN')}\n` +
        `Total External Samples Tested: ${totalSamples}\n` +
        `Partner External Labs Utilized: IITM SAIF, CSIR Labs, Sathyabama Univ., Madras Univ.\n\n` +
        `Breakdown:\n${lines || 'No entries logged yet.'}\n\n` +
        `Purpose: Demonstrating recurring external expenditure and urgency for university-supported instruments & scholar stipends.\n` +
        `Portal Record: ${PORTAL_URL}/#research-hub?tab=facilities`;

      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(report).then(() => toast('📋 VC Representation Summary copied to clipboard!')).catch(() => toast('ℹ️ Copy from console/dossier.'));
      } else {
        toast('ℹ️ Clipboard unavailable on this browser.');
      }
    },

    submitTalk: function (e) {
      e.preventDefault();
      const category = document.getElementById('rh-talk-category').value;
      const title = document.getElementById('rh-talk-title').value.trim();
      const speaker = document.getElementById('rh-talk-speaker').value.trim();
      const schedule = document.getElementById('rh-talk-schedule').value.trim();
      const link = document.getElementById('rh-talk-link').value.trim();
      const description = document.getElementById('rh-talk-desc').value.trim();
      if (!title || !speaker || !description) {
        toast('⚠️ Please enter title, speaker/host, and description.');
        return;
      }

      const talk = {
        id: 'RH-TALK-' + Date.now(),
        category,
        title,
        speaker,
        format: schedule || 'Coordinated via AUPA',
        schedule: schedule || 'Upcoming',
        description,
        link,
        rsvpCount: 1,
        timestamp: formatIstNow()
      };

      const list = getTalks();
      list.unshift(talk);
      writeJson(STORAGE_KEYS.TALKS, list);
      pushRecordToCloud('[AUPA_RH_TALK]', 'AUPA Lecture / Internship', category, title, talk, speaker);
      toast('✅ Lecture / Opportunity published to AUPA Research Hub!');
      render();
    },

    rsvpTalk: function (talkId) {
      const rsvps = readJson(STORAGE_KEYS.RSVPS, {});
      if (rsvps[talkId]) {
        toast('ℹ️ You have already registered interest for this session.');
        return;
      }
      const list = getTalks();
      const talk = list.find(t => t.id === talkId);
      if (!talk) return;
      talk.rsvpCount = (talk.rsvpCount || 0) + 1;
      rsvps[talkId] = true;
      writeJson(STORAGE_KEYS.TALKS, list);
      writeJson(STORAGE_KEYS.RSVPS, rsvps);
      const session = getSessionIdentity();
      pushRecordToCloud('[AUPA_RH_RSVP]', 'Lecture RSVP', talk.title, 'Lecture Interest Registered', { talkId }, session.name || 'AUPA Member');
      toast('🎓 Interest registered! Thank you for joining.');
      render();
    },

    toggleSyllabusTopic: function (topicId, isChecked) {
      const map = readJson(STORAGE_KEYS.SYLLABUS, {});
      map[topicId] = Boolean(isChecked);
      writeJson(STORAGE_KEYS.SYLLABUS, map);
      render();
    },

    submitMentor: function (e) {
      e.preventDefault();
      const name = document.getElementById('rh-mentor-name').value.trim();
      const batch = document.getElementById('rh-mentor-batch').value.trim();
      const exam = document.getElementById('rh-mentor-exam').value;
      const availability = document.getElementById('rh-mentor-avail').value.trim();
      const focus = document.getElementById('rh-mentor-focus').value.trim();
      if (!name || !availability || !focus) {
        toast('⚠️ Please fill in your name, availability, and guidance focus.');
        return;
      }

      const mentor = {
        id: 'RH-MNT-' + Date.now(),
        name,
        batch,
        exam,
        availability,
        focus,
        timestamp: formatIstNow()
      };

      const list = getMentors();
      list.unshift(mentor);
      writeJson(STORAGE_KEYS.MENTORS, list);
      pushRecordToCloud('[AUPA_RH_MENTOR]', 'CSIR-NET Alumni Mentor', exam, name, mentor, name);
      toast('✅ Thank you! You are now listed in the 2nd-Year M.Sc. Coaching Roster.');
      render();
    },

    shareHubWhatsApp: function () {
      const text = buildWhatsAppShareText();
      window.open(`https://api.whatsapp.com/send?text=${encodeURIComponent(text)}`, '_blank', 'noopener');
    },

    shareGatePackWhatsApp: function () {
      const msg =
        `📚🎓 *GATE Exam Study Material & Question Papers Added to AUPA Portal!*\n\n` +
        `Heartfelt thanks to *Mr. Sivakumar C (2018–2020 Batch, M.Sc. Materials Science)* for sharing his GATE preparation Google Drive archive in our AUPA group!\n\n` +
        `✅ *What's Included:*\n` +
        `• Materials Science Reference Books (V. Raghavan, Callister)\n` +
        `• Polymer Science & Engineering Textbooks (Gowariker, Billmeyer, Joel Fried, Anil Kumar & Gupta, Crawford)\n` +
        `• Combined Previous GATE Question Papers & Keys (till 2021) — Materials Science, Polymer Science, Thermodynamics, Engg. Maths & General Aptitude\n` +
        `• Polymer Test Series & Official GATE Syllabi\n\n` +
        `🔗 *Access on AUPA Portal:*\n${PORTAL_URL}/#research-hub?tab=csir-net\n\n` +
        `📂 *Direct Google Drive Folder:*\n${GATE_MATERIALS_PACK.driveUrl}`;
      window.open(`https://api.whatsapp.com/send?text=${encodeURIComponent(msg)}`, '_blank', 'noopener');
    },

    copyWhatsAppAnnouncement: function () {
      const text = buildWhatsAppShareText();
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => toast('📋 WhatsApp announcement copied! Paste it into any AUPA group.')).catch(() => toast('ℹ️ Could not copy automatically.'));
      }
    },

    shareItemWhatsApp: function (kind, id) {
      let msg = '';
      if (kind === 'pledge') {
        const item = getPledges().find(p => p.id === id);
        if (!item) return;
        msg = `🤝 *AUPA Scholar & Book Support Pledge*\n*Category:* ${item.type}\n*By:* ${item.contributor}\n${item.amountInr > 0 ? `*Amount:* ₹${Number(item.amountInr).toLocaleString('en-IN')}\n` : ''}${item.inKind ? `*Support:* ${item.inKind}\n` : ''}\n${item.notes}\n\n🔗 View & Pledge on AUPA:\n${PORTAL_URL}/#research-hub?tab=csr-stipend`;
      } else if (kind === 'talk') {
        const item = getTalks().find(t => t.id === id);
        if (!item) return;
        msg = `🔬 *AUPA Lecture & Research Opportunity*\n*Type:* ${item.category}\n*Title:* ${item.title}\n*Speaker / Host:* ${item.speaker}\n\n${item.description}\n\n🔗 Register Interest / View:\n${PORTAL_URL}/#research-hub?tab=lectures`;
      }
      if (msg) {
        window.open(`https://api.whatsapp.com/send?text=${encodeURIComponent(msg)}`, '_blank', 'noopener');
      }
    }
  };

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => window.AUPA_RESEARCH_SUPPORT_HUB.init());
  } else {
    window.AUPA_RESEARCH_SUPPORT_HUB.init();
  }
})();
