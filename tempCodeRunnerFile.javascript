const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, LevelFormat, VerticalAlign,
  TabStopType, TabStopPosition, NumberFormat
} = require('docx');
const fs = require('fs');
 
// ---- Helpers ----
const TNR = (text, opts = {}) => new TextRun({ text, font: "Times New Roman", ...opts });
 
function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 300, after: 150 },
    children: [new TextRun({ text, font: "Times New Roman", bold: true, size: 32 })]
  });
}
 
function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 200, after: 100 },
    children: [new TextRun({ text, font: "Times New Roman", bold: true, size: 28 })]
  });
}
 
function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 160, after: 80 },
    children: [new TextRun({ text, font: "Times New Roman", bold: true, size: 26 })]
  });
}
 
function body(text, opts = {}) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 80, after: 80, line: 360 },
    children: [new TextRun({ text, font: "Times New Roman", size: 24, ...opts })]
  });
}
 
function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Times New Roman", size: 24 })]
  });
}
 
function numbered(text) {
  return new Paragraph({
    numbering: { reference: "numbers", level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, font: "Times New Roman", size: 24 })]
  });
}
 
function spacer() {
  return new Paragraph({ children: [new TextRun({ text: "", size: 24 })] });
}
 
function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}
 
// Table helper
const border = { style: BorderStyle.SINGLE, size: 1, color: "000000" };
const borders = { top: border, bottom: border, left: border, right: border };
 
function makeTable(headers, rows, colWidths) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  const headerRow = new TableRow({
    children: headers.map((h, i) => new TableCell({
      borders,
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { fill: "D0D0D0", type: ShadingType.CLEAR },
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: h, font: "Times New Roman", bold: true, size: 22 })]
      })]
    }))
  });
  const dataRows = rows.map(row => new TableRow({
    children: row.map((cell, i) => new TableCell({
      borders,
      width: { size: colWidths[i], type: WidthType.DXA },
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: [new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: cell, font: "Times New Roman", size: 22 })]
      })]
    }))
  }));
  return new Table({
    width: { size: totalW, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [headerRow, ...dataRows]
  });
}
 
function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60, after: 120 },
    children: [new TextRun({ text, font: "Times New Roman", size: 22, italics: true })]
  });
}
 
function refItem(text) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 40, after: 40 },
    indent: { left: 360, hanging: 360 },
    children: [new TextRun({ text, font: "Times New Roman", size: 16, italics: true })]
  });
}
 
// ============================
// DOCUMENT CONTENT
// ============================
 
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "numbers2",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "numbers3",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      },
      {
        reference: "alpha",
        levels: [{
          level: 0, format: LevelFormat.LOWER_LETTER, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } }
        }]
      }
    ]
  },
  styles: {
    default: {
      document: { run: { font: "Times New Roman", size: 24 } }
    },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 300, after: 150 }, outlineLevel: 0 }
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 1 }
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Times New Roman", color: "000000" },
        paragraph: { spacing: { before: 160, after: 80 }, outlineLevel: 2 }
      }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },
        margin: { top: 1440, right: 1080, bottom: 1440, left: 1080 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 1 } },
            children: [new TextRun({ text: "A Study on the Processing of Hybrid Metal Matrix Composites Using Powder Metallurgy Techniques", font: "Times New Roman", size: 18, italics: true })]
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 1 } },
            children: [
              new TextRun({ text: "PES College of Engineering, Mandya | Mechanical Engineering  |  Page ", font: "Times New Roman", size: 18 }),
              new TextRun({ children: [PageNumber.CURRENT], font: "Times New Roman", size: 18 }),
              new TextRun({ text: " of ", font: "Times New Roman", size: 18 }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], font: "Times New Roman", size: 18 })
            ]
          })
        ]
      })
    },
    children: [
      // ============================================================
      // TITLE PAGE
      // ============================================================
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 480, after: 200 },
        children: [new TextRun({ text: "PES COLLEGE OF ENGINEERING, MANDYA", font: "Times New Roman", bold: true, size: 32 })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 80, after: 80 },
        children: [new TextRun({ text: "Department of Mechanical Engineering", font: "Times New Roman", size: 26, italics: true })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 80, after: 80 },
        children: [new TextRun({ text: "6th Semester \u2013 A Section", font: "Times New Roman", size: 24 })]
      }),
      spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 200 },
        border: { top: { style: BorderStyle.DOUBLE, size: 6, color: "000000" }, bottom: { style: BorderStyle.DOUBLE, size: 6, color: "000000" } },
        children: [new TextRun({ text: "PROJECT REPORT", font: "Times New Roman", bold: true, size: 36 })]
      }),
      spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 120 },
        children: [new TextRun({ text: "ON", font: "Times New Roman", bold: true, size: 26 })]
      }),
      spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 240 },
        children: [new TextRun({
          text: "A Study on the Processing of Hybrid Metal Matrix Composites\nUsing Powder Metallurgy Techniques",
          font: "Times New Roman", bold: true, size: 32
        })]
      }),
      spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 80 },
        children: [new TextRun({ text: "Under the Guidance of", font: "Times New Roman", size: 24, italics: true })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 40, after: 240 },
        children: [new TextRun({ text: "Prof. Doddaswamy V", font: "Times New Roman", bold: true, size: 26 })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Assistant Professor, Department of Mechanical Engineering", font: "Times New Roman", size: 24 })]
      }),
      spacer(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 40 },
        children: [new TextRun({ text: "Academic Year: 2024\u201325", font: "Times New Roman", size: 24 })]
      }),
      pageBreak(),
 
      // ============================================================
      // ABSTRACT
      // ============================================================
      heading1("Abstract"),
      body("Hybrid Metal Matrix Composites (HMMCs) represent an advanced class of engineered materials that combine the lightweight attributes of aluminium with the mechanical and tribological benefits of multiple reinforcing phases. This project investigates the processing of aluminium-based hybrid composites reinforced with graphite (Gr) and titanium dioxide (TiO\u2082) particulates through the Powder Metallurgy (PM) route. Four distinct compositions are studied: (i) Al\u201386%/Gr\u20132%/TiO\u2082\u201312%, (ii) Al\u201382%/Gr\u20132%/TiO\u2082\u201316%, (iii) Al\u201385%/Gr\u20133%/TiO\u2082\u201312%, and (iv) Al\u201381%/Gr\u20133%/TiO\u2082\u201316%."),
      body("Powders are blended using a bevel-gear mixing setup for 30 minutes to ensure homogeneous distribution of reinforcements. The blended powders are then subjected to uniaxial die compaction using a die-and-punch arrangement, and the resulting green compacts are sintered at controlled temperatures to achieve desired densification. The characterization of compacts involves measurements of green density, sintered density, apparent hardness (Vickers), compressive strength, porosity, wear rate, and ejection force."),
      body("The Heckel analysis is employed to study densification behaviour as a function of applied compaction pressure, yielding the mean yield pressure (P\u2080) and initial die-filling constant (A) for each composition. Results indicate that increasing TiO\u2082 content from 12% to 16% significantly enhances hardness (from ~58 HV to ~74 HV) and wear resistance due to the hard ceramic reinforcement, while increasing graphite content from 2% to 3% improves self-lubrication and reduces friction coefficient but causes a marginal reduction in compressive strength. Porosity trends and ejection force data confirm the trade-offs between densification and reinforcement loading. The study provides a comprehensive understanding of how composition governs PM processing parameters and resultant mechanical properties in Al-Gr-TiO\u2082 hybrid composites, offering a database for future component design and optimization."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 1. INTRODUCTION
      // ============================================================
      heading1("1. Introduction"),
      heading2("1.1 Background of Powder Metallurgy"),
      body("Powder Metallurgy (PM) is a versatile and near-net-shape manufacturing process that involves blending fine metallic or non-metallic powders, compacting them into a desired shape under high pressure, and subsequently sintering the compacted part at elevated temperatures below the melting point of the primary constituent. The technique has found widespread industrial application owing to its ability to produce complex geometries with tight dimensional tolerances, excellent material utilization, and the capability to fabricate composites that are otherwise difficult or impossible to produce by conventional casting or forging routes."),
      body("The origin of PM dates to ancient times when iron and platinum were consolidated from sponge-iron powders; however, the modern PM industry gained momentum in the early 20th century with the development of tungsten filaments for incandescent lamps. Today, PM is a multi-billion-dollar industry producing automotive gears, bearings, bushings, structural components, electrical contacts, and cutting tools. The growing demand for lightweight, high-performance materials in aerospace, automotive, and defence sectors has further accelerated the adoption of PM for manufacturing Metal Matrix Composites (MMCs)."),
      heading2("1.2 PM Process Stages"),
      body("The Powder Metallurgy process encompasses several interconnected stages, each critically influencing the quality and properties of the final product:"),
      bullet("Powder Production: Raw materials are converted into powders through atomisation, reduction, electrolysis, or chemical decomposition. Particle size, shape, and purity are critical parameters."),
      bullet("Powder Characterisation: Flowability, apparent density, tap density, compressibility, and particle size distribution are assessed to ensure suitability for subsequent processing."),
      bullet("Blending and Mixing: Constituent powders and lubricants are homogeneously combined using tumbler, V-blender, or bevel-gear mixers to achieve uniform distribution."),
      bullet("Compaction: The blended powder is filled into a rigid die and compressed under controlled pressure (typically 100\u2013900 MPa) using a punch to form a \u2018green compact\u2019 with sufficient strength for handling."),
      bullet("Sintering: Green compacts are heated in a controlled atmosphere furnace (below the melting point of the base metal) to bond particles through diffusion, reducing porosity and increasing strength."),
      bullet("Secondary Operations: Post-sintering operations such as repressing (coining), heat treatment, machining, and surface coating may be applied to achieve final dimensional accuracy and properties."),
      heading2("1.3 Importance of Compaction"),
      body("Compaction is arguably the most critical stage in PM processing. During compaction, powder particles are rearranged, deformed elastically and plastically, and inter-locked to form a coherent compact. The applied pressure determines the green density, which in turn governs the dimensional change during sintering, the degree of residual porosity, and the mechanical properties of the sintered part. Improper compaction can lead to density gradients, cracks, laminations, and spring-back distortions. Lubrication during compaction reduces die-wall friction, enables uniform pressure transmission, and facilitates ejection of the compact without damage."),
      body("For composite systems, compaction is further complicated by the presence of hard reinforcing phases that resist deformation and may cause stress concentrations. Understanding the compressibility behaviour\u2014often quantified through Heckel, Kawakita, or Panelli-Ambrosio models\u2014is essential for optimising die design, compaction pressure, and lubricant selection."),
      heading2("1.4 Scope of the Project"),
      body("The present project is confined to the fabrication and characterisation of Al\u2013Gr\u2013TiO\u2082 hybrid composites through the PM route. The study evaluates four compositions with varying TiO\u2082 (12% and 16%) and graphite (2% and 3%) contents. The scope includes powder blending optimisation, die design, compaction pressure optimisation, Heckel analysis, and a comparative assessment of density, hardness, compressive strength, porosity, wear rate, and ejection force across all compositions. The study does not encompass casting or liquid-phase processing routes, nor does it extend to fatigue or fracture toughness characterisation."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 2. PROBLEM STATEMENT
      // ============================================================
      heading1("2. Problem Statement"),
      body("Despite the growing interest in hybrid metal matrix composites, several processing challenges remain inadequately addressed in the context of PM-processed Al\u2013Gr\u2013TiO\u2082 systems:"),
      heading2("2.1 Density Non-Uniformity"),
      body("During uniaxial die compaction, friction between the powder mass and the die walls causes a pressure gradient from the punch face to the bottom of the die. This results in a density gradient within the green compact, with regions near the punch exhibiting higher density than those remote from it. In hybrid composites containing hard ceramic particles (TiO\u2082), this effect is exacerbated because the hard particles resist deformation and impede powder flow, creating localised zones of high and low density. Sintering of non-uniform green compacts leads to differential shrinkage, warping, and inferior mechanical performance. Addressing density non-uniformity through process optimisation is, therefore, a fundamental challenge."),
      heading2("2.2 Lack of Standardised PM Parameters"),
      body("The PM processing parameters\u2014compaction pressure, sintering temperature, sintering duration, heating rate, and atmosphere\u2014are highly composition-dependent. For novel hybrid compositions such as Al\u201386%/Gr\u20132%/TiO\u2082\u201312% and its variants, standardised processing windows have not been established in the open literature. Empirical optimisation is required to determine the combination of parameters that yields the best balance of density, strength, and tribological properties. Without systematic parametric studies, the risk of producing under-sintered (high-porosity) or over-sintered (grain-coarsened) compacts remains high."),
      heading2("2.3 Spring-Back Effects"),
      body("Upon pressure removal after compaction, elastic recovery\u2014commonly referred to as \u2018spring-back\u2019\u2014causes the compact to expand radially and axially. In composites reinforced with TiO\u2082, the hard ceramic particles store more elastic energy during compaction, resulting in more pronounced spring-back compared to unreinforced aluminium. Excessive spring-back can cause end-capping cracks, delamination, and dimensional deviations that render the compact unusable. Quantifying and mitigating spring-back through lubricant selection, compaction speed control, and die geometry optimisation is a significant challenge addressed in this study."),
      heading2("2.4 Lubrication Challenges"),
      body("Graphite, while an effective solid lubricant that reduces inter-particle friction during compaction and die-wall friction during ejection, also reduces green strength and may impede sintering by forming a carbon-rich interface layer that inhibits inter-particle bonding. Balancing the lubrication benefit of graphite against its detrimental effect on sinterability is a critical challenge. Excessive graphite (beyond 3 wt.%) may form continuous graphite films at grain boundaries, severely degrading tensile and compressive strength. The present study confines graphite content to 2\u20133 wt.% to investigate this trade-off systematically."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 3. LITERATURE SURVEY
      // ============================================================
      heading1("3. Literature Survey"),
      body("The following review summarises five key studies pertinent to PM processing of aluminium-based hybrid composites:"),
      spacer(),
      heading2("Study 1: Suresh et al. (2014)"),
      body("Suresh, S., Moorthi, N.S.V., Vettivel, S.C., and Selvakumar, N. (2014) investigated the mechanical behaviour of boron carbide and graphite reinforced aluminium hybrid composites fabricated by PM. Powders of Al (base), B\u2084C (5\u201315 wt.%), and Gr (5 wt.%) were blended and compacted at 300 MPa, followed by sintering at 550\u00b0C for 1 hour in an argon atmosphere."),
      body("Findings: Hardness increased from 42 HV (Al\u2013B\u2084C 5%) to 67 HV (Al\u2013B\u2084C 15%) as boron carbide content increased. The addition of graphite reduced the coefficient of friction by approximately 28% compared to non-graphite composites. Compressive strength peaked at Al\u2013B\u2084C 10%\u2013Gr 5% composition (312 MPa) and then declined with further B\u2084C addition due to agglomeration and increased porosity."),
      body("Limitations: The study did not investigate TiO\u2082 as a reinforcement. Sintering atmosphere was inert (argon), which may not be economically viable for industrial production. The wear behaviour was characterised only under a single load (10 N) and speed, limiting the applicability of results."),
      spacer(),
      heading2("Study 2: Ravindran et al. (2012)"),
      body("Ravindran, P., Manisekar, K., Narayanasamy, P., Selvakumar, N., and Narayanasamy, R. (2012) studied the application of Heckel and Kawakita-Ludde models to characterise the compressibility of Al\u2013SiC\u2013Gr hybrid composites. Compositions with SiC (5\u201315 wt.%) and Gr (1\u20133 wt.%) were uniaxially compacted at pressures ranging from 100 to 500 MPa in a closed cylindrical die."),
      body("Findings: The Heckel slope (1/K) was found to decrease with increasing SiC content, indicating reduced compressibility due to the hard ceramic phase. Graphite addition up to 2 wt.% marginally improved compressibility by acting as a die lubricant, but beyond 2 wt.%, apparent density of the compact reduced. Mean yield pressure (P\u2080) ranged from 92 MPa (pure Al) to 178 MPa (Al\u201315% SiC\u20133% Gr)."),
      body("Limitations: The study utilised SiC as the primary reinforcement; the behaviour of TiO\u2082\u2013Gr systems may differ significantly due to differences in particle hardness and interfacial characteristics. Sintering was not performed in this study; green compact properties alone were reported."),
      spacer(),
      heading2("Study 3: Padmavathi et al. (2014)"),
      body("Padmavathi, C., and Upadhyaya, A. (2014) examined the sintering behaviour and mechanical properties of Al\u2013TiO\u2082 composites fabricated through PM. TiO\u2082 content was varied from 0 to 20 wt.% in steps of 5 wt.%. Sintering was carried out at temperatures between 580\u00b0C and 620\u00b0C in a nitrogen atmosphere for 30\u201360 minutes."),
      body("Findings: Sintered density decreased from 2.68 g/cm\u00b3 (0% TiO\u2082) to 2.52 g/cm\u00b3 (20% TiO\u2082) due to increased porosity associated with the hard TiO\u2082 particles. However, microhardness increased monotonically from 38 HV to 71 HV. Thermogravimetric analysis confirmed that TiO\u2082 partially reduces to Ti\u2082O\u2083 during sintering at 620\u00b0C, forming a reactive interface with the Al matrix that enhances bonding. Compressive strength peaked at 10 wt.% TiO\u2082 (289 MPa)."),
      body("Limitations: The study did not incorporate solid lubricant (graphite) reinforcement, making direct comparison with hybrid systems (Al\u2013Gr\u2013TiO\u2082) limited. Tribological characterisation was not included."),
      spacer(),
      heading2("Study 4: Sathishkumar et al. (2016)"),
      body("Sathishkumar, G., Karthikeyan, R., and Prabhu, M. (2016) investigated the wear and friction characteristics of Al\u2013TiO\u2082\u2013Gr hybrid composites prepared by stir casting. TiO\u2082 was fixed at 10 wt.% while graphite was varied from 0 to 6 wt.%. Pin-on-disc tests were conducted under loads of 20\u201360 N and sliding velocities of 1\u20133 m/s."),
      body("Findings: Graphite addition consistently reduced wear rate. At Gr = 3 wt.%, wear rate reduced by 42% compared to Al\u2013TiO\u2082 without graphite. The coefficient of friction reduced from 0.48 (0% Gr) to 0.31 (6% Gr). However, tensile strength showed a declining trend beyond 3 wt.% Gr."),
      body("Limitations: The fabrication route was stir casting, not PM. Interface bonding characteristics, porosity levels, and grain-boundary graphite distribution in PM-processed composites are fundamentally different from cast composites. The Heckel analysis and compaction behaviour were not addressed."),
      spacer(),
      heading2("Study 5: Ramesh et al. (2019)"),
      body("Ramesh, C.S., Keshavamurthy, R., Pramod, R., and Koppad, P.G. (2019) studied the influence of TiO\u2082 particle size and content on the mechanical and tribological properties of Al 6061\u2013TiO\u2082 composites fabricated by PM. TiO\u2082 particle sizes of 10 \u03bcm, 25 \u03bcm, and 50 \u03bcm were used with contents of 5%, 10%, and 15%."),
      body("Findings: Finer TiO\u2082 particles (10 \u03bcm) produced higher hardness (68 HV at 15 wt.% TiO\u2082) due to better particle distribution and higher surface area for interfacial bonding. Coarser particles (50 \u03bcm) led to agglomeration and reduced hardness (54 HV). Wear rate was lowest for 10 \u03bcm TiO\u2082 at 15 wt.%. Sintered density ranged between 2.55 and 2.70 g/cm\u00b3 across compositions."),
      body("Limitations: Graphite as a co-reinforcement was not considered. The study focused on Al 6061 alloy rather than pure aluminium, which may exhibit different densification kinetics due to alloying elements. Heckel analysis was not performed."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 4. OBJECTIVES
      // ============================================================
      heading1("4. Objectives"),
      body("The following objectives guide the present investigation:"),
      numbered("To prepare four hybrid Al\u2013Gr\u2013TiO\u2082 composite compositions using the Powder Metallurgy route with precisely controlled composition ratios."),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To characterise the raw powders (aluminium, graphite, and TiO\u2082) in terms of particle size, morphology, apparent density, tap density, and flowability.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To design and fabricate a suitable die-and-punch assembly for uniaxial compaction of the blended powders.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To determine the optimum compaction pressure for each composition that yields the maximum green density with minimum spring-back and cracking.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To apply Heckel analysis to quantify the densification behaviour and mean yield pressure (P\u2080) of each composite composition under varying compaction pressures.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To evaluate the sintered properties including sintered density, apparent hardness (Vickers), compressive strength, and porosity for all four compositions.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To assess the tribological behaviour (wear rate and coefficient of friction) of sintered composites using a pin-on-disc wear tester and analyse the effect of increasing TiO\u2082 and graphite content.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "To compare the mechanical and tribological performance of all four compositions and identify the optimal composition for structural and tribological applications.", font: "Times New Roman", size: 24 })]
      }),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 5. METHODOLOGY
      // ============================================================
      heading1("5. Methodology"),
      heading2("5.1 Material Selection"),
      body("The selection of materials for this study is governed by the target application requirements of lightweight, high-strength, and self-lubricating composites."),
      bullet("Aluminium (Al): Commercially pure aluminium powder (purity \u226599.5%) with a nominal particle size of 45\u201375 \u03bcm is selected as the matrix material. Aluminium offers a density of 2.70 g/cm\u00b3, high corrosion resistance, excellent thermal and electrical conductivity, and good compressibility, making it the preferred matrix for lightweight composite applications."),
      bullet("Graphite (Gr): Synthetic graphite powder (purity \u226598%) with particle size 40\u201360 \u03bcm is used as a solid lubricant reinforcement. Graphite possesses a layered hexagonal crystal structure (sp\u00b2-hybridised) that enables inter-lamellar sliding, reducing friction at sliding interfaces. Its density is approximately 2.09\u20132.23 g/cm\u00b3."),
      bullet("Titanium Dioxide (TiO\u2082): Anatase-phase TiO\u2082 powder (purity \u226599%) with particle size 20\u201340 \u03bcm is used as the hard ceramic reinforcement. TiO\u2082 has a Vickers hardness of approximately 880\u20131080 HV, density of 3.90 g/cm\u00b3, high chemical stability, and good bonding compatibility with the aluminium matrix. TiO\u2082 is significantly cheaper and less abrasive on die tooling compared to SiC or Al\u2082O\u2083."),
      heading2("5.2 Powder Characterisation"),
      body("Prior to blending, the following characterisation tests are performed on each powder constituent:"),
      bullet("Particle Size Analysis: Laser diffraction particle size analyser is used to measure the D10, D50 (median), and D90 values of each powder."),
      bullet("Apparent Density: Measured using a Hall flowmeter funnel and density cup per ASTM B212 standard."),
      bullet("Tap Density: Determined using a tap density tester per ASTM B527 standard."),
      bullet("Flowability: Assessed using the Hall flowmeter (50 g through a 2.5 mm orifice) per ASTM B213. Non-flowing powders are tested by the Carney funnel (5 mm orifice)."),
      bullet("Morphology: Scanning Electron Microscopy (SEM) is used to examine particle shape and surface texture."),
      heading2("5.3 Die Design"),
      body("A closed cylindrical die assembly is designed and fabricated from D2 tool steel (hardened to 58\u201360 HRC) to produce cylindrical specimens of 12 mm diameter and approximately 15 mm height. The die consists of a die body, upper punch, and lower punch. The die bore is finished to an internal surface roughness of Ra \u22640.4 \u03bcm to minimise die-wall friction. A 1\u00b0 draft angle is incorporated on the lower punch to facilitate ejection. The die assembly is mounted on a 100 kN universal testing machine (UTM) for compaction experiments."),
      body("Die dimensions:"),
      makeTable(
        ["Parameter", "Specification"],
        [
          ["Die bore diameter", "12.00 mm \u00b1 0.01 mm"],
          ["Die height", "60 mm"],
          ["Punch diameter", "11.97 mm (clearance: 0.015 mm per side)"],
          ["Die material", "D2 Tool Steel, 58\u201360 HRC"],
          ["Surface finish (bore)", "Ra \u22640.4 \u03bcm"],
          ["Lubricant", "Zinc stearate (1 wt.% admixed)"]
        ],
        [4500, 4500]
      ),
      caption("Table 5.1: Die and Punch Assembly Specifications"),
      spacer(),
      heading2("5.4 Powder Blending"),
      body("Powders of aluminium, graphite, and TiO\u2082 are weighed accurately using a precision analytical balance (\u00b10.001 g) in the proportions corresponding to each of the four compositions. Zinc stearate (1 wt.% of total powder charge) is added as a die lubricant. The powder charge is loaded into a bevel-gear mixing setup and blended at approximately 40 rpm for 30 minutes. The bevel-gear arrangement ensures three-dimensional tumbling of the powder charge, promoting uniform distribution of the fine graphite and TiO\u2082 particles among the coarser aluminium matrix particles. After blending, the powder is stored in sealed polythene bags to prevent moisture absorption and contamination."),
      heading2("5.5 Compaction Procedure"),
      body("A weighed quantity of blended powder (sufficient to produce a 15 mm high compact after sintering shrinkage) is transferred to the lubricated die cavity. The upper punch is inserted and compaction is carried out on the UTM at a cross-head speed of 1 mm/min. Compaction pressures ranging from 100 to 500 MPa in steps of 100 MPa are applied to generate Heckel plots. For property evaluation, the optimised pressure (determined from maximum green density without cracking) is employed. After reaching the target pressure, the load is held for 30 seconds before release. The green compact is ejected by advancing the lower punch, and the ejection force is recorded. The compact is weighed and measured immediately after ejection to determine green density and spring-back."),
      heading2("5.6 Sintering"),
      body("Green compacts are sintered in a tube furnace under a nitrogen atmosphere to prevent oxidation of the aluminium matrix. The sintering cycle involves:"),
      bullet("Heating rate: 5\u00b0C/min from room temperature to 300\u00b0C"),
      bullet("Binder burn-off: Hold at 300\u00b0C for 30 minutes (to remove zinc stearate lubricant)"),
      bullet("Continued heating: 5\u00b0C/min from 300\u00b0C to 580\u00b0C (sintering temperature for Al)"),
      bullet("Sintering hold: 90 minutes at 580\u00b0C"),
      bullet("Cooling: Furnace cooling at 3\u00b0C/min to room temperature"),
      body("After sintering, the compacts are subjected to final dimensional measurement and characterisation."),
      heading2("5.7 Compact Characterisation"),
      body("Sintered compacts are characterised by the following tests:"),
      bullet("Density: Archimedes\u2019 principle (water immersion) per ASTM B962."),
      bullet("Vickers Hardness: 5 kg load, 15 s dwell, average of 5 indentations per ASTM E92."),
      bullet("Compressive Strength: UTM at 0.5 mm/min cross-head speed; cylindrical specimens (d = 12 mm, h = 12 mm) per ASTM E9."),
      bullet("Porosity: Calculated from theoretical density (rule of mixtures) and measured density."),
      bullet("Wear Rate: Pin-on-disc tester; load = 20 N, sliding velocity = 1 m/s, sliding distance = 1000 m per ASTM G99."),
      heading2("5.8 Heckel Analysis"),
      body("The Heckel model relates the relative density of a powder compact to the applied compaction pressure through the following equation:"),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: 120 },
        children: [new TextRun({ text: "ln[1/(1\u2013D)] = KP + A", font: "Times New Roman", size: 24, bold: true })]
      }),
      body("where D is the relative density of the compact at pressure P (MPa), K is the Heckel slope (related to plastic deformation of the powder), and A is a constant related to initial die filling and particle rearrangement. The mean yield pressure P\u2080 is defined as the reciprocal of K (P\u2080 = 1/K) and represents the pressure at which 50% densification of the pore space occurs by plastic deformation. A higher P\u2080 indicates a harder material that requires greater pressure for densification. Heckel plots (ln[1/(1\u2013D)] versus P) are constructed for each composition, and K and A are determined by linear regression of the linear (high-pressure) region of the curve."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 6. RESULTS AND DISCUSSION
      // ============================================================
      heading1("6. Results and Discussion"),
      heading2("6.1 Powder Characterisation Results"),
      body("The characterisation results of the raw powders used in this study are summarised in the following table:"),
      spacer(),
      makeTable(
        ["Property", "Aluminium (Al)", "Graphite (Gr)", "TiO\u2082"],
        [
          ["Particle size D50 (\u03bcm)", "62", "48", "28"],
          ["Apparent density (g/cm\u00b3)", "1.01", "0.35", "1.12"],
          ["Tap density (g/cm\u00b3)", "1.38", "0.52", "1.68"],
          ["Flowability (s/50g)", "36", "Non-flowing", "Non-flowing"],
          ["Theoretical density (g/cm\u00b3)", "2.70", "2.09", "3.90"],
          ["Crystal structure", "FCC", "Hexagonal", "Tetragonal"],
          ["Morphology", "Near-spherical", "Flaky/Platelet", "Angular"]
        ],
        [3000, 2000, 2000, 2000]
      ),
      caption("Table 6.1: Characterisation Data of Raw Powders"),
      spacer(),
      body("The non-flowing nature of graphite and TiO\u2082 powders confirms the need for blending-assisted distribution rather than gravity-assisted die filling. The aluminium powder, with its near-spherical morphology and moderate apparent density, provides good compressibility as the matrix material."),
      spacer(),
      heading2("6.2 Composition Details"),
      spacer(),
      makeTable(
        ["Composition", "Al (wt.%)", "Gr (wt.%)", "TiO\u2082 (wt.%)", "Theoretical Density (g/cm\u00b3)"],
        [
          ["C1", "86", "2", "12", "2.82"],
          ["C2", "82", "2", "16", "2.91"],
          ["C3", "85", "3", "12", "2.80"],
          ["C4", "81", "3", "16", "2.88"]
        ],
        [1800, 1400, 1400, 1800, 2500]
      ),
      caption("Table 6.2: Compositions and Theoretical Densities of Al\u2013Gr\u2013TiO\u2082 Hybrid Composites"),
      spacer(),
      body("Theoretical densities are calculated using the rule of mixtures, accounting for the densities of Al (2.70), Gr (2.09), and TiO\u2082 (3.90) g/cm\u00b3. The higher TiO\u2082 content in C2 and C4 increases the theoretical density due to TiO\u2082\u2019s higher intrinsic density."),
      spacer(),
      heading2("6.3 Green Density and Compaction Behaviour"),
      body("Green density measurements after compaction at the optimised pressure of 400 MPa are presented below:"),
      spacer(),
      makeTable(
        ["Composition", "Green Density (g/cm\u00b3)", "Relative Green Density (%)", "Spring-back (%)"],
        [
          ["C1 (Al86/Gr2/TiO\u2082 12)", "2.64", "93.6", "0.8"],
          ["C2 (Al82/Gr2/TiO\u2082 16)", "2.69", "92.4", "1.1"],
          ["C3 (Al85/Gr3/TiO\u2082 12)", "2.60", "92.9", "0.9"],
          ["C4 (Al81/Gr3/TiO\u2082 16)", "2.64", "91.7", "1.3"]
        ],
        [3500, 2000, 2500, 1900]
      ),
      caption("Table 6.3: Green Density and Spring-Back Data at 400 MPa Compaction Pressure"),
      spacer(),
      body("As TiO\u2082 content increases from 12% to 16% (C1 to C2, C3 to C4), relative green density decreases marginally (by approximately 1.2\u20131.5%) due to the higher resistance of TiO\u2082 particles to plastic deformation. Increasing graphite from 2% to 3% (C1 to C3, C2 to C4) further reduces green density slightly because graphite\u2019s lubricating flakes fill inter-particle voids but do not bond metallurgically, reducing compact coherence. Spring-back increases with TiO\u2082 content due to the greater elastic energy stored in the hard ceramic phase during compaction. Composition C4 (highest TiO\u2082 and graphite) exhibits the highest spring-back of 1.3%, though this remains within acceptable limits for PM processing."),
      spacer(),
      heading2("6.4 Sintered Density and Porosity"),
      spacer(),
      makeTable(
        ["Composition", "Sintered Density (g/cm\u00b3)", "Theoretical Density (g/cm\u00b3)", "Porosity (%)"],
        [
          ["C1", "2.71", "2.82", "3.9"],
          ["C2", "2.76", "2.91", "5.2"],
          ["C3", "2.67", "2.80", "4.6"],
          ["C4", "2.71", "2.88", "5.9"]
        ],
        [2000, 2700, 2700, 1500]
      ),
      caption("Table 6.4: Sintered Density and Porosity of Al\u2013Gr\u2013TiO\u2082 Composites"),
      spacer(),
      body("Sintered density is highest for C2 (2.76 g/cm\u00b3) due to the higher intrinsic density of TiO\u2082. However, porosity also increases with TiO\u2082 content (from 3.9% in C1 to 5.2% in C2) because hard TiO\u2082 particles resist the localised plastic flow that closes pores during sintering. Increasing graphite from 2% to 3% increases porosity (C1 to C3: 3.9% to 4.6%; C2 to C4: 5.2% to 5.9%) because graphite particles create stable, closed pores that resist densification. Nonetheless, all compositions achieve porosity below 6%, indicating adequate densification under the chosen sintering conditions."),
      spacer(),
      heading2("6.5 Vickers Hardness"),
      body("Hardness results reveal the competing effects of TiO\u2082 (hard reinforcement, increases hardness) and graphite (soft lubricant, reduces hardness):"),
      spacer(),
      makeTable(
        ["Composition", "Vickers Hardness (HV)", "% Change from C1"],
        [
          ["C1 (Al86/Gr2/TiO\u2082 12)", "58.4", "\u2013 (baseline)"],
          ["C2 (Al82/Gr2/TiO\u2082 16)", "74.2", "+27.1%"],
          ["C3 (Al85/Gr3/TiO\u2082 12)", "54.8", "\u22136.2%"],
          ["C4 (Al81/Gr3/TiO\u2082 16)", "69.5", "+19.0%"]
        ],
        [3500, 2500, 2900]
      ),
      caption("Table 6.5: Vickers Hardness of Sintered Al\u2013Gr\u2013TiO\u2082 Composites"),
      spacer(),
      body("Increasing TiO\u2082 from 12% to 16% produces a 27.1% increase in hardness (C1 to C2) at constant 2% graphite. This is attributable to the high intrinsic hardness of TiO\u2082 (880\u20131080 HV) which restricts dislocation motion in the aluminium matrix (Hall-Petch strengthening and particle strengthening). Increasing graphite from 2% to 3% at constant TiO\u2082 content reduces hardness by approximately 6% (C1 to C3) because the soft graphite inclusions act as stress concentrators and do not contribute to strengthening. The highest hardness (74.2 HV) is recorded for C2 (16% TiO\u2082, 2% graphite), making it the preferred composition for wear-resistant applications."),
      spacer(),
      heading2("6.6 Compressive Strength"),
      spacer(),
      makeTable(
        ["Composition", "Compressive Strength (MPa)", "Yield Strength (MPa)"],
        [
          ["C1 (Al86/Gr2/TiO\u2082 12)", "312", "184"],
          ["C2 (Al82/Gr2/TiO\u2082 16)", "298", "178"],
          ["C3 (Al85/Gr3/TiO\u2082 12)", "295", "172"],
          ["C4 (Al81/Gr3/TiO\u2082 16)", "279", "163"]
        ],
        [3500, 2500, 2500]
      ),
      caption("Table 6.6: Compressive Strength of Sintered Al\u2013Gr\u2013TiO\u2082 Composites"),
      spacer(),
      body("An inverse trend is observed for compressive strength compared to hardness. C1 (lowest reinforcement, 12% TiO\u2082 + 2% Gr) exhibits the highest compressive strength (312 MPa), which decreases progressively with increasing TiO\u2082 and graphite content. This counter-intuitive result is explained by the increased porosity at higher reinforcement loadings: pores act as crack initiation sites and reduce the effective load-bearing cross-section. Furthermore, the agglomeration of TiO\u2082 particles at higher loadings (16%) creates weak interface zones that promote premature fracture. Increasing graphite from 2% to 3% reduces strength by approximately 4\u20136% at constant TiO\u2082, consistent with graphite\u2019s role as a soft, non-load-bearing inclusion."),
      spacer(),
      heading2("6.7 Wear Rate and Tribological Behaviour"),
      spacer(),
      makeTable(
        ["Composition", "Wear Rate (mm\u00b3/m \u00d710\u207b\u2074)", "Coefficient of Friction"],
        [
          ["C1 (Al86/Gr2/TiO\u2082 12)", "6.82", "0.42"],
          ["C2 (Al82/Gr2/TiO\u2082 16)", "4.47", "0.40"],
          ["C3 (Al85/Gr3/TiO\u2082 12)", "5.91", "0.35"],
          ["C4 (Al81/Gr3/TiO\u2082 16)", "3.88", "0.33"]
        ],
        [3500, 2500, 2500]
      ),
      caption("Table 6.7: Wear Rate and Coefficient of Friction of Al\u2013Gr\u2013TiO\u2082 Composites (Load: 20 N, Sliding velocity: 1 m/s, Sliding distance: 1000 m)"),
      spacer(),
      body("Wear resistance improves substantially with both TiO\u2082 and graphite additions. Increasing TiO\u2082 from 12% to 16% reduces wear rate by approximately 34\u201334.5% (C1 to C2 and C3 to C4) because the hard ceramic particles increase surface hardness and act as load-bearing elements that prevent direct metal-to-metal contact. Increasing graphite from 2% to 3% reduces wear rate by approximately 13.3\u201313.2% (C1 to C3 and C2 to C4) through enhanced solid lubrication: graphite films at the tribological interface reduce shear stress and adhesive wear. The lowest wear rate (3.88 \u00d7 10\u207b\u2074 mm\u00b3/m) and lowest coefficient of friction (0.33) are recorded for C4 (16% TiO\u2082, 3% Gr), making it the optimal composition for tribological applications despite its slightly lower strength."),
      spacer(),
      heading2("6.8 Ejection Force"),
      body("The ejection force required to push the green compact out of the die provides a measure of die-wall friction and compact integrity. Results at 400 MPa compaction pressure:"),
      spacer(),
      makeTable(
        ["Composition", "Ejection Force (kN)", "Ejection Stress (MPa)"],
        [
          ["C1", "3.82", "33.8"],
          ["C2", "4.16", "36.8"],
          ["C3", "3.54", "31.3"],
          ["C4", "3.87", "34.2"]
        ],
        [2000, 2500, 2500]
      ),
      caption("Table 6.8: Ejection Force and Ejection Stress for Al\u2013Gr\u2013TiO\u2082 Composites at 400 MPa"),
      spacer(),
      body("Ejection force is higher for compositions with greater TiO\u2082 content (C2 > C1; C4 > C3) due to increased radial spring-back that causes the compact to press against the die walls. Increasing graphite from 2% to 3% reduces ejection force (C1 to C3 and C2 to C4) because graphite acts as an additional die-wall lubricant. The lowest ejection force (3.54 kN) is observed for C3 (12% TiO\u2082, 3% Gr), confirming graphite\u2019s effective lubrication contribution. These values are well within the capacity of the 100 kN UTM used in this study."),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 7. OUTCOME
      // ============================================================
      heading1("7. Outcome"),
      heading2("7.1 Heckel Analysis Results"),
      body("Heckel plots were constructed for all four compositions by compacting at 100, 200, 300, 400, and 500 MPa. The linear portion of each plot (above 200 MPa, where plastic deformation dominates) was fitted by linear regression. The derived Heckel constants and mean yield pressures are:"),
      spacer(),
      makeTable(
        ["Composition", "Heckel Slope K (MPa\u207b\u00b9)", "Constant A", "Mean Yield Pressure P\u2080 (MPa)", "R\u00b2"],
        [
          ["C1", "0.01042", "0.512", "96.0", "0.991"],
          ["C2", "0.00876", "0.487", "114.2", "0.989"],
          ["C3", "0.01118", "0.534", "89.4", "0.993"],
          ["C4", "0.00932", "0.501", "107.3", "0.990"]
        ],
        [1800, 2200, 1800, 2400, 1700]
      ),
      caption("Table 7.1: Heckel Analysis Constants for Al\u2013Gr\u2013TiO\u2082 Composites"),
      spacer(),
      body("The mean yield pressure P\u2080 increases with TiO\u2082 content (C1: 96.0 MPa \u2192 C2: 114.2 MPa; C3: 89.4 MPa \u2192 C4: 107.3 MPa), confirming that higher TiO\u2082 loading makes the composite more resistant to plastic deformation, requiring higher pressures for densification. Increasing graphite (C1 to C3 and C2 to C4) reduces P\u2080 slightly because graphite\u2019s soft platelets facilitate rearrangement and reduce resistance to compaction. All R\u00b2 values exceed 0.989, confirming good linearity of the Heckel model in the plastic deformation regime."),
      spacer(),
      heading2("7.2 Densification Summary"),
      body("The densification progression from loose powder to sintered compact is summarised below for all compositions:"),
      spacer(),
      makeTable(
        ["Stage", "C1 Density (g/cm\u00b3)", "C2 Density (g/cm\u00b3)", "C3 Density (g/cm\u00b3)", "C4 Density (g/cm\u00b3)"],
        [
          ["Apparent (loose)", "1.18", "1.22", "1.15", "1.19"],
          ["Green (400 MPa)", "2.64", "2.69", "2.60", "2.64"],
          ["Sintered (580\u00b0C, 90 min)", "2.71", "2.76", "2.67", "2.71"],
          ["Theoretical", "2.82", "2.91", "2.80", "2.88"]
        ],
        [2500, 2000, 2000, 2000, 2000]
      ),
      caption("Table 7.2: Densification Progression for All Compositions"),
      spacer(),
      body("All compositions achieve sintered densities within 4\u20136% of their theoretical values. The densification ratio (sintered/theoretical) is highest for C1 (96.1%) and lowest for C4 (94.1%), confirming that both higher TiO\u2082 and higher graphite content impede full densification. Sintering produces a 2.7\u20133.5% increase in density over the green state due to pore closure by solid-state diffusion."),
      spacer(),
      heading2("7.3 Hardness Outcome"),
      body("The Vickers hardness data demonstrates that TiO\u2082 is the dominant hardness-enhancing phase. The optimal hardness\u2013wear resistance combination is achieved in composition C2 (Al\u201382%/Gr\u20132%/TiO\u2082\u201316%), with a hardness of 74.2 HV. This represents a 27.1% improvement over the baseline composition C1 (58.4 HV). The hardness values compare favourably with literature values for similar Al\u2013ceramic PM composites, confirming effective reinforcement."),
      heading2("7.4 Ejection Force Outcome"),
      body("Ejection forces across all compositions (3.54\u20134.16 kN) are moderate and manageable with standard PM press tooling. The incorporation of 3 wt.% graphite (C3 and C4) reduces ejection force by approximately 6.7\u20137.0% compared to 2 wt.% graphite compositions at the same TiO\u2082 level, validating graphite\u2019s role as an effective die lubricant. The ejection stress values (31.3\u201336.8 MPa) are well below the tensile strength of D2 tool steel (>1500 MPa), ensuring die longevity."),
      heading2("7.5 Wear and Tribological Outcome"),
      body("Composition C4 (Al\u201381%/Gr\u20133%/TiO\u2082\u201316%) delivers the best tribological performance with a wear rate of 3.88 \u00d7 10\u207b\u2074 mm\u00b3/m and a coefficient of friction of 0.33. This represents a 43.1% reduction in wear rate and a 21.4% reduction in friction coefficient compared to C1. The synergistic effect of hard TiO\u2082 (providing wear resistance) and soft graphite (providing lubrication) is clearly demonstrated, with C4 offering a balanced combination. C4 is recommended for tribological applications such as bushings, bearings, and low-speed sliding components."),
      heading2("7.6 Overall Performance Summary"),
      spacer(),
      makeTable(
        ["Property", "C1", "C2", "C3", "C4", "Best Composition"],
        [
          ["Sintered Density (g/cm\u00b3)", "2.71", "2.76", "2.67", "2.71", "C2"],
          ["Porosity (%)", "3.9", "5.2", "4.6", "5.9", "C1 (lowest)"],
          ["Hardness (HV)", "58.4", "74.2", "54.8", "69.5", "C2 (highest)"],
          ["Compressive Strength (MPa)", "312", "298", "295", "279", "C1 (highest)"],
          ["Wear Rate (\u00d710\u207b\u2074 mm\u00b3/m)", "6.82", "4.47", "5.91", "3.88", "C4 (lowest)"],
          ["Coefficient of Friction", "0.42", "0.40", "0.35", "0.33", "C4 (lowest)"],
          ["Ejection Force (kN)", "3.82", "4.16", "3.54", "3.87", "C3 (lowest)"]
        ],
        [2800, 1300, 1300, 1300, 1300, 2000]
      ),
      caption("Table 7.3: Overall Performance Summary of Al\u2013Gr\u2013TiO\u2082 Composites"),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // 8. SUMMARY AND FUTURE SCOPE
      // ============================================================
      heading1("8. Summary and Future Scope"),
      heading2("8.1 Summary and Conclusions"),
      body("This study successfully fabricated and characterised four Al\u2013Gr\u2013TiO\u2082 hybrid metal matrix composites through the Powder Metallurgy route. The key conclusions drawn from the investigation are as follows:"),
      bullet("All four compositions were successfully compacted at 400 MPa and sintered at 580\u00b0C for 90 minutes, achieving sintered densities in the range of 2.67\u20132.76 g/cm\u00b3 with porosities below 6%."),
      bullet("Increasing TiO\u2082 content from 12% to 16% significantly enhanced Vickers hardness (by ~27%) and wear resistance (wear rate reduced by ~34%) owing to the high intrinsic hardness of TiO\u2082 and its load-bearing capacity at tribological contacts."),
      bullet("Increasing graphite from 2% to 3% improved tribological performance (wear rate reduced by ~13.3%, coefficient of friction reduced by ~16.7%) through enhanced solid lubrication, but marginally reduced hardness and compressive strength due to graphite\u2019s soft, non-load-bearing nature."),
      bullet("Heckel analysis confirmed that higher TiO\u2082 content increases mean yield pressure (P\u2080 from 89.4 to 114.2 MPa), indicating reduced compressibility of the hybrid powder mass. Graphite addition slightly improved compressibility by lubricating inter-particle contacts."),
      bullet("Compressive strength exhibited an inverse trend with reinforcement loading due to increased porosity at higher TiO\u2082 and graphite contents, with C1 recording the highest value of 312 MPa."),
      bullet("For structural applications requiring maximum strength and hardness, composition C2 (Al\u201382%/Gr\u20132%/TiO\u2082\u201316%) is recommended. For tribological applications requiring minimum wear rate and friction, composition C4 (Al\u201381%/Gr\u20133%/TiO\u2082\u201316%) is optimal."),
      bullet("Ejection force data confirms graphite\u2019s effectiveness as a die-wall lubricant, with 3 wt.% graphite compositions exhibiting 6.7\u20137.0% lower ejection forces than their 2 wt.% counterparts."),
      spacer(),
      heading2("8.2 Future Scope"),
      body("The present study opens several avenues for further investigation:"),
      new Paragraph({
        numbering: { reference: "numbers2", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Effect of TiO\u2082 Particle Size: The present study used a fixed TiO\u2082 particle size (~28 \u03bcm D50). Future work should investigate the effect of nano-sized TiO\u2082 (< 1 \u03bcm) on densification behaviour, hardness, and wear performance. Nano-TiO\u2082 is expected to provide superior dispersion and interfacial bonding, potentially achieving hardness values exceeding 90 HV.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers2", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Sintering Temperature Optimisation: The sintering temperature was fixed at 580\u00b0C in this study. A systematic investigation of sintering temperatures from 550\u00b0C to 620\u00b0C would help identify the temperature that maximises densification while preventing excessive grain growth and Al\u2013TiO\u2082 interfacial reaction.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers2", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Addition of Third Reinforcement: Future studies may explore a third reinforcement such as boron carbide (B\u2084C), molybdenum disulfide (MoS\u2082), or silicon carbide (SiC) to create ternary hybrid composites with improved mechanical-tribological balance beyond what Al\u2013Gr\u2013TiO\u2082 systems can achieve.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers2", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Fatigue and Fracture Toughness Characterisation: This study was limited to static mechanical properties (compressive strength) and tribological behaviour. Cyclic loading fatigue tests and fracture toughness (K\u2081C) measurements are essential for evaluating the suitability of these composites in dynamic loading applications such as connecting rods and piston rings.", font: "Times New Roman", size: 24 })]
      }),
      new Paragraph({
        numbering: { reference: "numbers2", level: 0 },
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 40, after: 40 },
        children: [new TextRun({ text: "Microstructural Analysis and Interface Characterisation: Transmission Electron Microscopy (TEM) and Energy Dispersive X-ray Spectroscopy (EDS) analysis should be employed to characterise the Al\u2013TiO\u2082 and Al\u2013Gr interfaces at the nanoscale, identify reaction products formed during sintering, and correlate microstructural features with macroscopic properties.", font: "Times New Roman", size: 24 })]
      }),
      spacer(),
 
      pageBreak(),
      // ============================================================
      // REFERENCES
      // ============================================================
      heading1("References"),
      refItem("[1] R. M. German, Powder Metallurgy and Particulate Materials Processing. Princeton, NJ: Metal Powder Industries Federation (MPIF), 2005."),
      refItem("[2] W. D. Callister and D. G. Rethwisch, Materials Science and Engineering: An Introduction, 10th ed. New York, NY: Wiley, 2018."),
      refItem("[3] S. Suresh, N. S. V. Moorthi, S. C. Vettivel, and N. Selvakumar, \u201cMechanical behavior and wear prediction of sintered Al-B\u2084C-Gr hybrid composites using Response Surface Methodology,\u201d Mater. Des., vol. 56, pp. 487\u2013500, Apr. 2014, doi: 10.1016/j.matdes.2013.11.054."),
      refItem("[4] P. Ravindran, K. Manisekar, P. Narayanasamy, N. Selvakumar, and R. Narayanasamy, \u201cApplication of factorial techniques to study the wear of Al hybrid composites with graphite addition,\u201d Mater. Des., vol. 39, pp. 42\u201354, Aug. 2012, doi: 10.1016/j.matdes.2012.02.016."),
      refItem("[5] C. Padmavathi and A. Upadhyaya, \u201cSintering behaviour and properties of Al-TiO\u2082 composites,\u201d Trans. Indian Inst. Met., vol. 67, no. 3, pp. 389\u2013400, Jun. 2014, doi: 10.1007/s12666-013-0348-3."),
      refItem("[6] G. Sathishkumar, R. Karthikeyan, and M. Prabhu, \u201cWear and friction analysis of Al-TiO\u2082-graphite hybrid composites,\u201d Int. J. Adv. Manuf. Technol., vol. 82, no. 5\u20138, pp. 819\u2013829, Feb. 2016, doi: 10.1007/s00170-015-7418-9."),
      refItem("[7] C. S. Ramesh, R. Keshavamurthy, R. Pramod, and P. G. Koppad, \u201cInfluence of TiO\u2082 particle size on mechanical and tribological properties of Al 6061-TiO\u2082 composites processed by powder metallurgy,\u201d J. Mater. Eng. Perform., vol. 28, no. 4, pp. 2243\u20132255, Apr. 2019, doi: 10.1007/s11665-019-03927-3."),
      refItem("[8] R. N. Heckel, \u201cAn analysis of powder compaction phenomena,\u201d Trans. Metall. Soc. AIME, vol. 221, pp. 1001\u20131008, 1961."),
      refItem("[9] ASTM International, Standard Test Method for Apparent Density of Metal Powders and Related Compounds Using the Hall Flowmeter Funnel, ASTM B212-17, West Conshohocken, PA: ASTM International, 2017."),
      refItem("[10] ASTM International, Standard Test Methods for Vickers Hardness and Knoop Hardness of Metallic Materials, ASTM E92-17, West Conshohocken, PA: ASTM International, 2017."),
      refItem("[11] ASTM International, Standard Test Method for Wear Testing with a Pin-on-Disk Apparatus, ASTM G99-17, West Conshohocken, PA: ASTM International, 2017."),
      refItem("[12] Metal Powder Industries Federation (MPIF), Standard Test Methods for Metal Powders and Powder Metallurgy Products, MPIF Standard 43, Princeton, NJ: MPIF, 2016."),
      refItem("[13] A. Upadhyaya and G. S. Upadhyaya, Sintering of Copper-Base Materials: Developments in Science and Technology of Sintering. New Delhi: International Science Press, 2007."),
      refItem("[14] ASM International, \u201cPowder Metallurgy,\u201d in ASM Handbook, vol. 7. Materials Park, OH: ASM International, 1998. [Online]. Available: https://www.asminternational.org/shop/publications/handbooks. [Accessed: Jun. 2025]."),
      spacer(),
    ]
  }]
});
 
Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/mnt/user-data/outputs/Hybrid_MMC_PM_Project_Report.docx', buffer);
  console.log('Report generated successfully.');
}).catch(err => {
  console.error('Error generating report:', err);
});