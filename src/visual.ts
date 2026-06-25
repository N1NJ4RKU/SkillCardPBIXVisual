/**
 *  Power BI Visual
 *
 *  Copyright (c) Microsoft Corporation
 *  All rights reserved.
 *  MIT License
 *
 *  Permission is hereby granted, free of charge, to any person obtaining a copy
 *  of this software and associated documentation files (the ""Software""), to deal
 *  in the Software without restriction, including without limitation the rights
 *  to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
 *  copies of the Software, and to permit persons to whom the Software is
 *  furnished to do so, subject to the following conditions:
 *
 *  The above copyright notice and this permission notice shall be included in
 *  all copies or substantial portions of the Software.
 *
 *  THE SOFTWARE IS PROVIDED *AS IS*, WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
 *  IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
 *  FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
 *  AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
 *  LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
 *  OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
*  SOFTWARE.
*/

"use strict";

// Import necessary modules for the visual.
import "core-js/stable";
import "./../style/visual.less";

// Power BI visuals API.
import powerbi from "powerbi-visuals-api";
import VisualConstructorOptions = powerbi.extensibility.visual.VisualConstructorOptions;
import VisualUpdateOptions = powerbi.extensibility.visual.VisualUpdateOptions;
import IVisual = powerbi.extensibility.visual.IVisual;
import DataView = powerbi.DataView;
import IVisualHost = powerbi.extensibility.visual.IVisualHost;
import DataViewCategoryColumn = powerbi.DataViewCategoryColumn;

// Utilities for formatting settings.
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import { VisualSettings } from "./settings";

/**
 * Defines the static, hardcoded taxonomy for the skills matrix.
 * This structure provides the canonical list of disciplines and expertises,
 * ensuring a consistent layout for the radar chart.
 * `sortKey` is used to order the expertises around the chart.
 */
export const HARDCODED_TAXONOMY = [
    { discipline: "Detection Engineering and Threat Hunting", expertise: "Security Monitoring & Detection Engineering", sortKey: 1 },
    { discipline: "Detection Engineering and Threat Hunting", expertise: "Threat Hunting & Investigation",             sortKey: 2 },
    { discipline: "Detection Engineering and Threat Hunting", expertise: "Digital Forensics & Incident Response",         sortKey: 3 },
    
    { discipline: "Security Research and Pen-testing",        expertise: "Vulnerability Research & Exploit Development", sortKey: 4 },
    { discipline: "Security Research and Pen-testing",        expertise: "Security Product Research & Tools Development",sortKey: 5 },
    { discipline: "Security Research and Pen-testing",        expertise: "Penetration Testing & Red Teaming",            sortKey: 6 },
    
    { discipline: "Threat Intelligence and MA/RE",            expertise: "Malware Analysis & Reverse Engineering",       sortKey: 7 },
    { discipline: "Threat Intelligence and MA/RE",            expertise: "Technical Collection & Sensor Development",    sortKey: 8 },
    { discipline: "Threat Intelligence and MA/RE",            expertise: "Technical Research & Analysis",                sortKey: 9 },
    
    { discipline: "Cyber Infrastructure and Governance",       expertise: "Range Environment Setup, Automation & Instrumentation", sortKey: 10 },
    { discipline: "Cyber Infrastructure and Governance",       expertise: "Network Defence & Cybersecurity Hardening",     sortKey: 11 },
    { discipline: "Cyber Infrastructure and Governance",       expertise: "Audit & Governance",                            sortKey: 12 }
];

/**
 * Defines the scoring weights for different certification proficiency levels.
 * These are used to calculate the raw score for an expertise.
 */
const PROFICIENCY_WEIGHTS: Record<string, number> = {
    "Master":       6,
    "Advance":      2,
    "Intermediate": 1
};

/** The maximum possible score an expertise can have after capping. */
const MAX_SCORE = 6;
/** Fallback colors to use for disciplines if the user-defined colors are invalid. */
const DISC_COLORS_FALLBACK = ["#2D5016", "#3D1A6E", "#6E3D1A", "#1A5E6E"];
/** Defines the fractional values for the concentric rings on the radar chart (e.g., 25%, 50%, 75%, 100% of max radius). */
const RING_LEVELS = [1/6, 2/6, 3/6, 4/6, 5/6, 1.0];

/**
 * Represents a single data point on the radar chart, corresponding to one expertise.
 */
interface ExpertisePoint {
    expertise:      string;                                                       // The name of the expertise.
    sortKey:        number;                                                       // The key for sorting this point around the chart.
    score:          number;                                                       // The final score, normalized to a 0-100 scale for plotting.
    cappedScore:    number;                                                       // The raw calculated score, capped at MAX_SCORE.
    level:          string;                                                       // The proficiency level derived from the score (e.g., "Master").
    hasData:        boolean;                                                      // True if there is certification data for this expertise.
    discipline:     string;                                                       // The discipline this expertise belongs to.
    discIndex:      number;                                                       // The color index for the discipline.
    scoreBreakdown?: { master: number; advance: number; intermediate: number }; // A breakdown of the number of certs at each level.
}

/**
 * Represents a group of related expertises that form a single discipline.
 */
interface DisciplineGroup {
    name:       string;           // The name of the discipline.
    colorIndex: number;         // The index used to color the discipline's arc and labels.
    points:     ExpertisePoint[]; // The list of expertise points belonging to this group.
}

/**
 * The main data structure that holds all parsed and processed information needed to render the visual.
 */
interface ParsedData {
    personName: string | null;                                             // The name of the person being assessed.
    groups:     DisciplineGroup[];                                           // An array of all discipline groups.
    allPoints:  ExpertisePoint[];                                          // A flattened list of all expertise points, sorted by sortKey.
    certCounts:  { master: number; advance: number; intermediate: number }; // A count of total certifications at each proficiency level.
}

/**
 * Normalizes a string by converting it to lower case, removing extra spaces, and trimming whitespace.
 * This is used for case-insensitive and whitespace-insensitive comparisons.
 * @param s The string to normalize.
 * @returns The normalized string.
 */
function normKey(s: string): string {
    return s.toLowerCase().replace(/\s+/g, " ").trim();
}

/**
 * Finds the best matching expertise key from the hardcoded taxonomy for a given certificate expertise.
 * It first attempts a direct, normalized match. If that fails, it performs a fuzzy match based on
 * the number of common leading characters, requiring at least an 80% match of the shorter string's length.
 * @param certNorm The normalized certificate expertise from the data source.
 * @param taxonomyNormToCanonical A map from normalized expertise (from taxonomy) to its original, canonical form.
 * @returns The best matching canonical expertise key, or null if no good match is found.
 */
function findBestExpertiseKey(
    certNorm: string,
    taxonomyNormToCanonical: Map<string, string>
): string | null {
    // 1. Attempt a direct match using the normalized key.
    if (taxonomyNormToCanonical.has(certNorm)) {
        return taxonomyNormToCanonical.get(certNorm)!;
    }

    // 2. If no direct match, perform a fuzzy match to find the best alternative.
    let bestKey: string | null = null;
    let bestLen = 0;
    taxonomyNormToCanonical.forEach((canonical, taxNorm) => {
        let common = 0;
        const minLen = Math.min(certNorm.length, taxNorm.length);
        // Count common characters from the start of the string.
        while (common < minLen && certNorm[common] === taxNorm[common]) common++;
        
        // A match is considered "good enough" if the common prefix length is at least 80% of the shorter string's length.
        const threshold = minLen * 0.8;
        if (common > bestLen && common >= threshold) {
            bestLen = common;
            bestKey = canonical;
        }
    });
    return bestKey;
}

/**
 * The main class for the Skills Matrix Card visual.
 */
export class SkillsMatrixCard implements IVisual {
    private host:                      IVisualHost;
    private container:                 HTMLElement;
    private formattingSettings:        VisualSettings;
    private formattingSettingsService: FormattingSettingsService;
    private svgNS = "http://www.w3.org/2000/svg"; // XML namespace for creating SVG elements

    /**
     * Creates an instance of the SkillsMatrixCard.
     * @param options The constructor options provided by Power BI.
     */
    constructor(options: VisualConstructorOptions) {
        this.host                      = options.host;
        this.container                 = options.element;
        // Basic styling for the visual's container.
        this.container.style.overflow   = "auto";
        this.container.style.fontFamily = "'Segoe UI', Tahoma, Geneva, Verdana, sans-serif";
        this.container.style.boxSizing  = "border-box";
        this.formattingSettingsService  = new FormattingSettingsService();
    }

    /**
     * The main update loop for the visual. This is called by Power BI whenever the data,
     * viewport, or formatting settings change.
     * @param options The update options provided by Power BI.
     */
    public update(options: VisualUpdateOptions): void {
        // Clear any existing content from the container.
        this.container.textContent = "";

        // Get the latest formatting settings from the properties pane.
        this.formattingSettings = this.formattingSettingsService.populateFormattingSettingsModel(VisualSettings, options.dataViews[0]);

        const dv: DataView = options.dataViews && options.dataViews[0];
        // Parse the raw Power BI data into our custom `ParsedData` structure.
        const data = this.parseData(dv);

        // If there's no data to display, render a message instead of the chart.
        if (data.allPoints.length === 0) {
            this.renderEmpty("Hardcoded schema configuration layout missing.");
            return;
        }

        // Render the complete visual with the parsed data and current viewport dimensions.
        this.renderFull(data, options.viewport.width, options.viewport.height);
    }

    /**
     * A helper function to find a data category column by its assigned role in the data mapping.
     * @param cats The list of all category columns from the data view.
     * @param role The role name to search for (e.g., "personName").
     * @returns The found category column, or undefined if not found.
     */
    private getCategoryColumn(cats: DataViewCategoryColumn[], role: string): DataViewCategoryColumn | undefined {
        return cats.find(c => c.source && c.source.roles && c.source.roles[role]);
    }

    /**
     * Parses the raw DataView from Power BI into the structured `ParsedData` format required for rendering.
     * This is the core data processing logic for the visual.
     * @param dv The DataView object from Power BI.
     * @returns A `ParsedData` object containing all information needed for rendering.
     */
    private parseData(dv: DataView): ParsedData {
        const certCounts = { master: 0, advance: 0, intermediate: 0 };
        const cats = dv?.categorical?.categories || [];

        // Create a "master list" from the hardcoded taxonomy, adding a canonical key for unique identification.
        const masterList = HARDCODED_TAXONOMY.map(item => ({
            discipline: item.discipline,
            expertise: item.expertise,
            sortKey: item.sortKey,
            canonicalKey: `${item.discipline}||${item.expertise}` // A unique key for a discipline-expertise pair.
        }));

        // Sort the list by the predefined sort key.
        masterList.sort((a, b) => a.sortKey - b.sortKey);

        // Create maps for quick, case-insensitive lookups of disciplines and expertises.
        const expertiseMap = new Map<string, string>();  // normKey -> canonical
        const disciplineMap = new Map<string, string>(); // normKey -> canonical
        const seenCanonical = new Set<string>();         // Set of canonical keys for quick existence checks.

        for (const item of masterList) {
            expertiseMap.set(normKey(item.expertise), item.expertise);
            disciplineMap.set(normKey(item.discipline), item.discipline);
            seenCanonical.add(item.canonicalKey);
        }

        // Initialize discipline groups based on the master list.
        const groupMap = new Map<string, DisciplineGroup>();
        let colorIdx = 0;
        for (const exp of masterList) {
            if (!groupMap.has(exp.discipline)) {
                groupMap.set(exp.discipline, {
                    name:       exp.discipline,
                    colorIndex: colorIdx++,
                    points:     []
                });
            }
        }

        // Retrieve all data columns by their roles.
        const personCol         = this.getCategoryColumn(cats, "personName");
        const certDisciplineCol = this.getCategoryColumn(cats, "certDiscipline");
        const certExpertiseCol  = this.getCategoryColumn(cats, "certExpertise");
        const proficiencyCol    = this.getCategoryColumn(cats, "proficiency");
        const certNameCol       = this.getCategoryColumn(cats, "certName");

        // This map will store the calculated scores for every person and every expertise found in the data.
        const allPersonScores = new Map<string, Map<string, { master: number; advance: number; intermediate: number; total: number }>>();
        // This set tracks unique certifications to avoid double-counting if the data is not aggregated.
        const countedCerts = new Set<string>();

        // Check if all necessary data columns are present.
        const hasActualData =
            personCol?.values?.length       &&
            certDisciplineCol?.values?.length &&
            certExpertiseCol?.values?.length  &&
            proficiencyCol?.values?.length &&
            certNameCol?.values?.length;

        // --- DATA AGGREGATION AND SCORING LOOP ---
        if (hasActualData) {
            const scoreRowCount = personCol.values.length;
            for (let i = 0; i < scoreRowCount; i++) {
                // Extract and trim data for the current row.
                const person      = String(personCol.values[i]        ?? "").trim();
                const certDisc    = String(certDisciplineCol.values[i] ?? "").trim();
                const certExp     = String(certExpertiseCol.values[i]  ?? "").trim();
                const proficiency = String(proficiencyCol.values[i]    ?? "").trim();
                const certName    = String(certNameCol.values[i]       ?? "").trim();

                // Skip rows with incomplete essential data.
                if (!person || !certDisc || !certExp || !certName) continue;
                // Get the weight for the current proficiency level.
                const weight = PROFICIENCY_WEIGHTS[proficiency];
                if (weight == null) continue;

                // Count each unique certificate once for the KPI display.
                const certUniqueKey = `${person}|${certName}|${proficiency}`;
                if (!countedCerts.has(certUniqueKey)) {
                    if (proficiency === 'Master') certCounts.master++;
                    else if (proficiency === 'Advance') certCounts.advance++;
                    else if (proficiency === 'Intermediate') certCounts.intermediate++;
                    countedCerts.add(certUniqueKey);
                }

                // Match the data's discipline and expertise to the canonical taxonomy.
                const canonicalDisc = disciplineMap.get(normKey(certDisc));
                if (!canonicalDisc) continue; // Skip if discipline is not in our taxonomy.

                const canonicalExp = findBestExpertiseKey(normKey(certExp), expertiseMap);
                if (!canonicalExp) continue; // Skip if expertise cannot be matched.

                const canonicalKey = `${canonicalDisc}||${canonicalExp}`;
                if (!seenCanonical.has(canonicalKey)) continue; // Ensure the combined key is valid.

                // --- AGGREGATE SCORES ---
                // Get or create the score map for the current person.
                if (!allPersonScores.has(person)) allPersonScores.set(person, new Map());
                const personMap = allPersonScores.get(person)!;

                // Get or create the score object for the current expertise.
                if (!personMap.has(canonicalKey)) {
                    personMap.set(canonicalKey, { master: 0, advance: 0, intermediate: 0, total: 0 });
                }
                const scoreInfo = personMap.get(canonicalKey)!;
                // Add the proficiency weight to the total raw score.
                scoreInfo.total += weight;
                // Increment the count for the specific proficiency level.
                if (proficiency === 'Master') scoreInfo.master++;
                else if (proficiency === 'Advance') scoreInfo.advance++;
                else if (proficiency === 'Intermediate') scoreInfo.intermediate++;
            }
        }

        // Determine the person to display. For simplicity, we take the first non-empty person name found.
        let personName: string | null = null;
        if (personCol?.values?.length) {
            for (const v of personCol.values) {
                const s = String(v ?? "").trim();
                if (s) { personName = s; break; }
            }
        }

        // Get the scores for the selected person.
        const personScores = personName
            ? (allPersonScores.get(personName) ?? new Map<string, { master: number; advance: number; intermediate: number; total: number }>())
            : new Map<string, { master: number; advance: number; intermediate: number; total: number }>();

        const allPoints: ExpertisePoint[] = [];

        // --- FINAL POINT CALCULATION LOOP ---
        // Iterate through the canonical master list to create a point for every expertise, whether it has data or not.
        for (const masterExp of masterList) {
            const group  = groupMap.get(masterExp.discipline)!;
            const scoreDetails = personScores.get(masterExp.canonicalKey);
            const hasData = !!scoreDetails;

            // This is the core business logic for determining the final "capped" score.
            let cappedScore = 1;
            if (hasData && scoreDetails) {
                const { master, advance, intermediate } = scoreDetails;
                if (master > 0) {
                    cappedScore = 6;
                } else if (advance >= 2) {
                    cappedScore = 5;
                } else if (advance === 1 && intermediate >= 2) {
                    cappedScore = 4;
                } else if (advance === 1 && intermediate === 1) {
                    cappedScore = 3;
                } else if (advance === 1) {
                    cappedScore = 3;
                } else if (intermediate > 0) {
                    cappedScore = 2;
                } else {
                    cappedScore = 1;
                }
            }
            cappedScore = Math.min(cappedScore, MAX_SCORE);

            // Normalize the score to a 0-100 scale for plotting on the radar chart.
            const normalised = (cappedScore / MAX_SCORE) * 100;
            const score = isFinite(normalised) ? normalised : 0;
            
            let level: string;
            if (cappedScore >= 6) {
                level = "Master";
            } else if (cappedScore >= 4) {
                level = "Advance";
            } else if (cappedScore >= 2) {
                level = "Intermediate";
            } else {
                level = "None";
            }

            // Create the final ExpertisePoint object.
            const point: ExpertisePoint = {
                expertise:  masterExp.expertise,
                sortKey:    masterExp.sortKey,
                score,
                cappedScore,
                level:      level,
                hasData,
                discipline: masterExp.discipline,
                discIndex:  group.colorIndex,
                scoreBreakdown: hasData && scoreDetails ? { master: scoreDetails.master, advance: scoreDetails.advance, intermediate: scoreDetails.intermediate } : undefined
            };
            group.points.push(point);
            allPoints.push(point);
        }

        // Sort points within each group and the overall point list.
        groupMap.forEach(g => g.points.sort((a, b) => a.sortKey - b.sortKey));
        allPoints.sort((a, b) => a.sortKey - b.sortKey);

        return { personName, groups: Array.from(groupMap.values()), allPoints, certCounts };
    }

    /**
     * Renders the complete visual by assembling its constituent parts: header, KPIs, radar chart, and legend.
     * @param data The fully parsed and processed data for the visual.
     * @param vw The current viewport width.
     * @param vh The current viewport height.
     */
    private renderFull(data: ParsedData, vw: number, vh: number): void {
        const s       = this.formattingSettings;
        const PADDING = 14;
    
        // Main wrapper div with flexbox layout.
        const wrap = this.div({
            padding: `${PADDING}px`, boxSizing: "border-box",
            width: `${vw}px`, height: `${vh}px`,
            display: "flex", flexDirection: "column", gap: "12px"
        });
    
        // Add header if enabled and a person's name is available.
        if (s.card.showPersonName.value && data.personName) {
            wrap.appendChild(this.buildHeader(data.personName));
        }
    
        // Add KPI section.
        wrap.appendChild(this.buildKPI(data));
    
        // Create a wrapper for the SVG to handle centering and sizing.
        const svgWrap = this.div({
            position: "relative", flexGrow: "1",
            display: "grid", placeItems: "center", minHeight: "0",
            width: "100%", height: "100%"
        });
        wrap.appendChild(svgWrap);
    
        // Add legend if enabled.
        if (s.legend.show.value) {
            wrap.appendChild(this.buildLegend(data.groups));
        }
    
        this.container.appendChild(wrap);
    
        // IMPORTANT: The SVG's dimensions must be calculated *after* its container (`svgWrap`)
        // has been added to the DOM. Otherwise, `clientWidth` and `clientHeight` will be 0.
        const svgWidth = svgWrap.clientWidth;
        const svgHeight = svgWrap.clientHeight;
        
        // Build and append the radar chart SVG if the dimensions are valid.
        if (svgWidth > 0 && svgHeight > 0) {
            svgWrap.appendChild(this.buildRadar(data, svgWidth, svgHeight));
        }
    }

    /**
     * Builds the header element containing the person's avatar and name.
     * @param name The name of the person.
     * @returns The header HTMLElement.
     */
    private buildHeader(name: string): HTMLElement {
        const s = this.formattingSettings.header;
        const hdr = this.div({
            display: "flex", alignItems: "center", gap: "12px",
            borderBottom: "1.5px solid #1A1A2E", paddingBottom: "10px"
        });

        // Generate initials for the avatar (e.g., "John Doe" -> "JD").
        const initials = name.split(" ").filter(Boolean).slice(0, 2)
            .map(w => w[0]).join("").toUpperCase();

        const avatar = this.div({
            width: "40px", height: "40px", borderRadius: "50%",
            background: s.avatarBackgroundColor.value.value,
            color: s.avatarFontColor.value.value,
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: "13px", fontWeight: "500", flexShrink: "0"
        });
        avatar.textContent = initials;

        const nameWrap = this.div({});
        const nameEl   = this.el("div", { fontSize: `${s.nameFontSize.value}px`, fontWeight: "500", color: "#1A1A2E" });
        nameEl.textContent = name;
        const sub = this.el("div", { fontSize: `${s.subtitleFontSize.value}px`, color: "#888", marginTop: "1px" });
        sub.textContent = "Skills Assessment";
        nameWrap.appendChild(nameEl);
        nameWrap.appendChild(sub);

        const badge = this.div({
            marginLeft: "auto", fontSize: "9px", fontWeight: "600",
            color: "#fff", background: "#1A1A2E",
            padding: "3px 8px", borderRadius: "4px",
            letterSpacing: "0.8px", textTransform: "uppercase", flexShrink: "0"
        });
        badge.textContent = "Skills Matrix";

        hdr.appendChild(avatar); hdr.appendChild(nameWrap); hdr.appendChild(badge);
        return hdr;
    }

    /**
     * Builds the KPI (Key Performance Indicators) section displaying certification counts.
     * @param data The parsed data containing certification counts.
     * @returns The KPI grid HTMLElement.
     */
    private buildKPI(data: ParsedData): HTMLElement {
        const s = this.formattingSettings.kpi;
        const totalCerts = data.certCounts.master + data.certCounts.advance + data.certCounts.intermediate;

        const grid = this.div({ display: "grid", gridTemplateColumns: "repeat(4, minmax(0, 1fr))", gap: "8px" });

        // Create a card for each KPI.
        for (const st of [
            { val: String(totalCerts),   lbl: "Total Certs"  },
            { val: String(data.certCounts.master), lbl: "Master"       },
            { val: String(data.certCounts.advance),  lbl: "Advance" },
            { val: String(data.certCounts.intermediate), lbl: "Intermediate"       }
        ]) {
            const card = this.div({ background: s.backgroundColor.value.value, borderRadius: "6px", padding: "8px 10px" });
            const val  = this.el("div", { fontSize: `${s.valueFontSize.value}px`, fontWeight: "500", color: s.valueFontColor.value.value });
            val.textContent = st.val;
            const lbl  = this.el("div", { fontSize: `${s.labelFontSize.value}px`, color: s.labelFontColor.value.value, marginTop: "2px" });
            lbl.textContent = st.lbl;
            card.appendChild(val); card.appendChild(lbl); grid.appendChild(card);
        }
        return grid;
    }

    /**
     * Builds the main radar chart as an SVG element. This is where most of the visual complexity lies.
     * @param data The parsed data.
     * @param width The width of the SVG container.
     * @param height The height of the SVG container.
     * @returns The radar chart SVGSVGElement.
     */
    private buildRadar(data: ParsedData, width: number, height: number): SVGSVGElement {
        const pts = data.allPoints;
        const N   = pts.length; // The number of axes on the chart.

        if (N === 0) return document.createElementNS(this.svgNS, "svg") as SVGSVGElement;

        const s = this.formattingSettings;
        const geom = s.geometry;
        const style = s.radarStyle;
        const poly = s.polygonAndDots;

        // Core dimensions and calculations for the radar chart.
        const CX    = width / 2;
        const CY    = height / 2;
        const R_MAX = (Math.min(width, height) / 2) * geom.radarSizeRatio.value; // The maximum radius of the chart.

        // Get discipline colors from settings, with fallbacks for invalid color strings.
        const discColors = [
            s.discipline.disciplineColor_0.value.value,
            s.discipline.disciplineColor_1.value.value,
            s.discipline.disciplineColor_2.value.value,
            s.discipline.disciplineColor_3.value.value
        ].map((c, i) => this.isValidCSSColor(c) ? c : DISC_COLORS_FALLBACK[i]);

        // --- SVG SETUP ---
        const svg = document.createElementNS(this.svgNS, "svg") as SVGSVGElement;
        svg.setAttribute("width",   String(width));
        svg.setAttribute("height",  String(height));
        svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
        svg.style.width = "100%";
        svg.style.height = "100%";

        // SVG definitions for reusable elements like filters and paths.
        const defs = document.createElementNS(this.svgNS, "defs");
        svg.appendChild(defs);

        // A filter to add a white "glow" around text, improving readability against dark backgrounds.
        const filter = document.createElementNS(this.svgNS, "filter");
        filter.setAttribute("id", "text-glow");
        const feDropShadow = document.createElementNS(this.svgNS, "feDropShadow");
        feDropShadow.setAttribute("dx", "0"); feDropShadow.setAttribute("dy", "0");
        feDropShadow.setAttribute("stdDeviation", "2"); feDropShadow.setAttribute("flood-color", "#fff");
        filter.appendChild(feDropShadow); defs.appendChild(filter);

        // --- POLAR COORDINATE HELPERS ---
        const gapRad       = (geom.sectorGap.value * Math.PI) / 180; // The gap between discipline arcs.
        const anglePerAxis = (2 * Math.PI) / N;
        const axisAngle    = (i: number) => -Math.PI / 2 + i * anglePerAxis; // Calculate the angle for the i-th axis.
        const polar        = (a: number, r: number): [number, number] => [CX + r * Math.cos(a), CY + r * Math.sin(a)]; // Convert polar to Cartesian coordinates.

        // --- DRAW CONCENTRIC RINGS AND LABELS ---
        for (const frac of RING_LEVELS) {
            const ring = document.createElementNS(this.svgNS, "circle");
            ring.setAttribute("cx",           CX.toFixed(1));
            ring.setAttribute("cy",           CY.toFixed(1));
            ring.setAttribute("r",            (R_MAX * frac).toFixed(1));
            ring.setAttribute("fill",         "none");
            ring.setAttribute("stroke",       style.ringsColor.value.value);
            ring.setAttribute("stroke-width", String(style.ringsStrokeWidth.value));
            svg.appendChild(ring);

            // Add labels for each ring (e.g., "1.5", "3.0", "4.5", "6.0").
            const [lx, ly] = polar(-Math.PI / 2, R_MAX * frac);
            svg.appendChild(this.svgText(String(frac * MAX_SCORE), lx + 3, ly - 3, 9, "#AAAAAA", "start"));
        }

        // --- DRAW AXIS SPOKES ---
        pts.forEach((_, i) => {
            const [x2, y2] = polar(axisAngle(i), R_MAX);
            const line = document.createElementNS(this.svgNS, "line");
            line.setAttribute("x1",           CX.toFixed(1));
            line.setAttribute("y1",           CY.toFixed(1));
            line.setAttribute("x2",           x2.toFixed(1));
            line.setAttribute("y2",           y2.toFixed(1));
            line.setAttribute("stroke",       style.axisColor.value.value);
            line.setAttribute("stroke-width", String(style.axisStrokeWidth.value));
            svg.appendChild(line);
        });

        // --- DRAW EXPERTISE LABELS (at the end of spokes) ---
        pts.forEach((p, i) => {
            const a        = axisAngle(i);
            const [lx, ly] = polar(a, R_MAX * geom.labelRatio.value);
            
            // Adjust text-anchor for better readability based on position.
            const ta: "start" | "middle" | "end" = lx < CX - 15 ? "end" : lx > CX + 15 ? "start" : "middle";
            const color = discColors[p.discIndex % discColors.length];

            // --- TEXT WRAPPING LOGIC ---
            // Split text by newline characters or before an ampersand.
            const initialParts = p.expertise.split(/\n|(?= & )/);
            const parts: string[] = [];
            const maxLineLength = 24; // Max characters per line before wrapping.
            
            initialParts.forEach(part => {
                const trimmed = part.trim();
                if (trimmed.length === 0) return;

                // If a part is too long, break it down by words.
                if (trimmed.length > maxLineLength && trimmed.includes(' ')) {
                    const words = trimmed.split(' ');
                    let currentLine = '';
                    for (const word of words) {
                        if (currentLine.length + word.length + 1 > maxLineLength) {
                            if (currentLine) parts.push(currentLine);
                            currentLine = word;
                        } else {
                            currentLine = (currentLine ? `${currentLine} ` : '') + word;
                        }
                    }
                    if (currentLine) parts.push(currentLine);
                } else {
                    parts.push(trimmed);
                }
            });

            const lineH = 11; // Line height for multi-line text.
            const totalH = (parts.length - 1) * lineH;

            // Create a separate <text> element for each line.
            parts.forEach((line, li) => {
                const t = this.svgText(line, lx, ly - totalH / 2 + li * lineH, 9.5, color, ta, "500");
                t.setAttribute("dominant-baseline", "middle");
                svg.appendChild(t);
            });
        });

        // --- DRAW DISCIPLINE ARCS AND LABELS ---
        data.groups.forEach((group, gi) => {
            // Find the start and end indices for the current discipline group.
            const idxs = pts.map((p, i) => p.discIndex === group.colorIndex ? i : -1).filter(i => i >= 0);
            if (idxs.length === 0) return;

            const first = idxs[0];
            const last  = idxs[idxs.length - 1];
            // Calculate the start and end angles for the arc, accounting for gaps.
            const aS    = axisAngle(first) - anglePerAxis / 2 + gapRad / 2;
            const aE    = axisAngle(last)  + anglePerAxis / 2 - gapRad / 2;
            const color = discColors[group.colorIndex % discColors.length];

            // Calculate arc properties based on formatting settings.
            const arcR = R_MAX * (geom.arcInnerRatio.value + geom.arcOuterRatio.value) / 2;
            const strokeW = R_MAX * (geom.arcOuterRatio.value - geom.arcInnerRatio.value);
            const [ax1, ay1] = polar(aS, arcR);
            const [ax2, ay2] = polar(aE, arcR);
            const largeArc   = (aE - aS) > Math.PI ? 1 : 0; // SVG arc flag.
            
            // Create the visible, thick, semi-transparent arc path.
            const arcD = `M${ax1.toFixed(1)},${ay1.toFixed(1)} A${arcR.toFixed(1)},${arcR.toFixed(1)} 0 ${largeArc},1 ${ax2.toFixed(1)},${ay2.toFixed(1)}`;
            const arcPath = document.createElementNS(this.svgNS, "path");
            arcPath.setAttribute("d", arcD); arcPath.setAttribute("fill", "none");
            arcPath.setAttribute("stroke", color); arcPath.setAttribute("stroke-width", strokeW.toFixed(1));
            arcPath.setAttribute("opacity", "0.2"); svg.appendChild(arcPath);

            // --- ARC TEXT PATH ---
            // Create a second, invisible path in the <defs> section for the text to follow.
            const textR      = R_MAX * (geom.arcInnerRatio.value + geom.arcOuterRatio.value) / 2;
            const [tx1, ty1] = polar(aS, textR); const [tx2, ty2] = polar(aE, textR);
            const pathId     = `disc-path-${gi}`;

            const textArcD   = `M${tx1.toFixed(1)},${ty1.toFixed(1)} A${textR.toFixed(1)},${textR.toFixed(1)} 0 ${largeArc},1 ${tx2.toFixed(1)},${ty2.toFixed(1)}`;
            const pathEl = document.createElementNS(this.svgNS, "path");
            pathEl.setAttribute("id", pathId); pathEl.setAttribute("d", textArcD); pathEl.setAttribute("fill", "none");
            defs.appendChild(pathEl);

            // Create the <text> element that links to the path.
            const discText   = document.createElementNS(this.svgNS, "text");
            discText.setAttribute("filter", "url(#text-glow)"); // Apply the glow for readability.
            const textPathEl = document.createElementNS(this.svgNS, "textPath");
            textPathEl.setAttribute("href",              `#${pathId}`);
            textPathEl.setAttribute("startOffset",       "50%"); // Center the text on the arc.
            textPathEl.setAttribute("text-anchor",       "middle");
            textPathEl.setAttribute("fill",              color);
            textPathEl.setAttribute("font-size",         "9px");
            textPathEl.setAttribute("font-weight",       "600");
            textPathEl.setAttribute("dominant-baseline", "middle");
            textPathEl.textContent = s.discipline[`disciplineName_${group.colorIndex}`].value;
            discText.appendChild(textPathEl); svg.appendChild(discText);
        });

        // --- DRAW SCORE POLYGON ---
        const polyPts = pts.map((p, i) => polar(axisAngle(i), R_MAX * p.score / 100));
        const scorePoly    = document.createElementNS(this.svgNS, "polygon");
        scorePoly.setAttribute("points",       polyPts.map(p => `${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(" "));
        scorePoly.setAttribute("fill",         this.tierColor("Master")); // Fill color is based on the highest tier.
        scorePoly.setAttribute("fill-opacity", String(poly.polygonFillOpacity.value));
        scorePoly.setAttribute("stroke",       this.tierColor("Master"));
        scorePoly.setAttribute("stroke-width", String(poly.polygonStrokeWidth.value));
        svg.appendChild(scorePoly);
        
        // --- DRAW LEADER OVERLAY --- 
        if (s.overlay.showOverlay.value) {
            const profileNum = Math.round(s.overlay.profileSelection.value);
            let profile;
            switch (profileNum) {
                case 2:  profile = s.profile2; break;
                case 3:  profile = s.profile3; break;
                default: profile = s.profile1; break;
            }
            
            const leaderScores = [
                profile.score_1.value, profile.score_2.value, profile.score_3.value, profile.score_4.value, 
                profile.score_5.value, profile.score_6.value, profile.score_7.value, profile.score_8.value, 
                profile.score_9.value, profile.score_10.value, profile.score_11.value, profile.score_12.value
            ];

            const leaderPts = leaderScores.map((score, i) => polar(axisAngle(i), R_MAX * (score / MAX_SCORE)));
            const leaderPoly = document.createElementNS(this.svgNS, "polygon");
            leaderPoly.setAttribute("points", leaderPts.map(p => `${p[0].toFixed(1)},${p[1].toFixed(1)}`).join(" "));
            leaderPoly.setAttribute("fill", s.overlay.overlayColor.value.value);
            leaderPoly.setAttribute("fill-opacity", String(s.overlay.overlayFillOpacity.value));
            leaderPoly.setAttribute("stroke", s.overlay.overlayColor.value.value);
            leaderPoly.setAttribute("stroke-width", String(s.overlay.overlayStrokeWidth.value));
            svg.appendChild(leaderPoly);
        }

        // --- DRAW DOTS ON POLYGON AND TOOLTIPS ---
        polyPts.forEach((pt, i) => {
            const p = pts[i];
            if (p.hasData) {
                // If there is data, draw a solid dot.
                const dot = document.createElementNS(this.svgNS, "circle");
                dot.setAttribute("cx",           pt[0].toFixed(1));
                dot.setAttribute("cy",           pt[1].toFixed(1));
                dot.setAttribute("r",            String(poly.dotRadius.value));
                dot.setAttribute("fill",         this.tierColor(p.level)); // Color the dot based on the score level.
                dot.setAttribute("stroke",       "#FFFFFF");
                dot.setAttribute("stroke-width", String(poly.dotStrokeWidth.value));
                
                // Add a <title> element to the dot to create a native browser tooltip.
                const titleEl = document.createElementNS(this.svgNS, "title");
                let tooltipText = `${p.expertise} — Score: ${p.cappedScore} (${p.level})`;
                if (p.scoreBreakdown) {
                    const breakdownParts: string[] = [];
                    if (p.scoreBreakdown.master > 0) breakdownParts.push(`${p.scoreBreakdown.master} Master`);
                    if (p.scoreBreakdown.advance > 0) breakdownParts.push(`${p.scoreBreakdown.advance} Advance`);
                    if (p.scoreBreakdown.intermediate > 0) breakdownParts.push(`${p.scoreBreakdown.intermediate} Intermediate`);
                    if (breakdownParts.length > 0) tooltipText += `\n(${breakdownParts.join(", ")})`;
                }
                titleEl.textContent = tooltipText;
                dot.appendChild(titleEl); svg.appendChild(dot);
            } else {
                // If there's no data, draw a small, empty ring at the center.
                const [cx, cy] = polar(axisAngle(i), 0);
                const ring = document.createElementNS(this.svgNS, "circle");
                ring.setAttribute("cx",           cx.toFixed(1));
                ring.setAttribute("cy",           cy.toFixed(1));
                ring.setAttribute("r",            "3");
                ring.setAttribute("fill",         "none");
                ring.setAttribute("stroke",       this.tierColor("None"));
                ring.setAttribute("stroke-width", "1");
                const titleEl = document.createElementNS(this.svgNS, "title");
                titleEl.textContent = `${p.expertise} — No data`;
                ring.appendChild(titleEl); svg.appendChild(ring);
            }
        });

        return svg;
    }

    /**
     * Builds the legend section of the visual, showing color keys for disciplines and proficiency levels.
     * @param groups The discipline groups.
     * @returns The legend HTMLElement.
     */
    private buildLegend(groups: DisciplineGroup[]): HTMLElement {
        const wrap = this.div({ borderTop: "0.5px solid #E0E0E0", paddingTop: "10px", display: "flex", flexWrap: "wrap", gap: "12px 20px" });
        const s = this.formattingSettings;
        const discColors = [
            s.discipline.disciplineColor_0.value.value,
            s.discipline.disciplineColor_1.value.value,
            s.discipline.disciplineColor_2.value.value,
            s.discipline.disciplineColor_3.value.value
        ].map((c, i) => this.isValidCSSColor(c) ? c : DISC_COLORS_FALLBACK[i]);

        // Create legend items for each discipline.
        groups.forEach(g => {
            const item   = this.div({ display: "flex", alignItems: "center", gap: "5px", fontSize: "10px", color: "#555" });
            const swatch = this.div({ width: "10px", height: "10px", borderRadius: "2px", background: discColors[g.colorIndex % discColors.length], flexShrink: "0" });
            const lbl = this.el("span");
            lbl.textContent = s.discipline[`disciplineName_${g.colorIndex}`].value;
            item.appendChild(swatch); item.appendChild(lbl); wrap.appendChild(item);
        });

        // Create legend items for each proficiency tier.
        const pSettings = s.proficiency;
        [
            { label: `Master (≥${pSettings.scoreThresholdMaster.value}%)`, color: pSettings.colorMaster.value.value },
            { label: `Advance (${pSettings.scoreThresholdAdvance.value}–${pSettings.scoreThresholdMaster.value-1}%)`, color: pSettings.colorAdvance.value.value },
            { label: `Intermediate (<${pSettings.scoreThresholdAdvance.value}%)`, color: pSettings.colorIntermediate.value.value },
            { label: "No data", color: pSettings.colorNone.value.value, hollow: true }
        ].forEach(t => {
            const item   = this.div({ display: "flex", alignItems: "center", gap: "5px", fontSize: "10px", color: "#555" });
            const swatch = this.div({
                width: "10px", height: "10px", borderRadius: "50%",
                background:   (t as any).hollow ? "none"   : t.color, // "hollow" for the "No data" item.
                border:       (t as any).hollow ? `1.5px solid ${t.color}` : "none",
                flexShrink:   "0"
            });
            const lbl = this.el("span"); lbl.textContent = t.label;
            item.appendChild(swatch); item.appendChild(lbl); wrap.appendChild(item);
        });
        
        // Add legend item for the overlay
        if (s.overlay.showOverlay.value) {
            const profileNum = Math.round(s.overlay.profileSelection.value);
            let profile;
            switch (profileNum) {
                case 2:  profile = s.profile2; break;
                case 3:  profile = s.profile3; break;
                default: profile = s.profile1; break;
            }
            const item = this.div({ display: "flex", alignItems: "center", gap: "5px", fontSize: "10px", color: "#555" });
            const swatch = this.div({ width: "10px", height: "10px", borderRadius: "2px", background: s.overlay.overlayColor.value.value, flexShrink: "0" });
            const lbl = this.el("span");
            lbl.textContent = profile.profileName.value;
            item.appendChild(swatch); item.appendChild(lbl); wrap.appendChild(item);
        }

        return wrap;
    }

    /**
     * Renders a message in the center of the visual when there is no data to display.
     * @param message The message to display.
     */
    private renderEmpty(message: string): void {
        const msg = this.div({
            display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
            height: "100%", width: "100%", color: "#AAAAAA", fontSize: "13px", textAlign: "center", gap: "8px",
            padding: "20px", boxSizing: "border-box"
        });
        const txt = this.el("div"); txt.textContent = message; msg.appendChild(txt);
        this.container.appendChild(msg);
    }

    /**
     * Converts a normalized score (0-100) into a proficiency level string ("Master", "Advance", "Intermediate").
     * @param score The normalized score.
     * @returns The proficiency level string.
     */
    private scoreToLevel(score: number): string {
        const p = this.formattingSettings.proficiency;
        // Ensure thresholds are within a valid 0-100 range.
        let masterT = Math.min(100, Math.max(0, isFinite(p.scoreThresholdMaster.value)       ? p.scoreThresholdMaster.value       : 75));
        let advanceT  = Math.min(100, Math.max(0, isFinite(p.scoreThresholdAdvance.value) ? p.scoreThresholdAdvance.value : 40));
        // Ensure master threshold is always greater than advance threshold.
        if (masterT <= advanceT) masterT = Math.min(100, advanceT + 1);
        
        if (score >= masterT) return "Master";
        if (score >= advanceT)  return "Advance";
        return "Intermediate";
    }

    /**
     * Gets the appropriate color for a given proficiency level from the formatting settings.
     * @param level The proficiency level ("Master", "Advance", etc.).
     * @returns The corresponding CSS color string.
     */
    private tierColor(level: string): string {
        const p = this.formattingSettings.proficiency;
        switch (level.toLowerCase()) {
            case "master":       return p.colorMaster.value.value;
            case "advance":      return p.colorAdvance.value.value;
            case "intermediate": return p.colorIntermediate.value.value;
            default:             return p.colorNone.value.value;
        }
    }

    /**
     * Checks if a string is a valid CSS color by assigning it to a temporary DOM element's
     * style and checking if the browser was able to parse it.
     * @param value The string to check.
     * @returns True if the string is a valid CSS color, false otherwise.
     */
    private isValidCSSColor(value: string): boolean {
        if (!value || typeof value !== "string") return false;
        const probe = document.createElement("div");
        probe.style.color = ""; // Reset
        probe.style.color = value;
        // If the browser could parse `value`, `probe.style.color` will not be an empty string.
        return probe.style.color !== "";
    }

    /**
     * A helper function to create an HTMLElement with optional inline styles.
     * @param tag The tag name of the element (e.g., "div", "span").
     * @param styles An optional object of CSS styles to apply.
     * @returns The created HTMLElement.
     */
    private el(tag: string, styles?: Partial<CSSStyleDeclaration>): HTMLElement {
        const el = document.createElement(tag);
        if (styles) Object.assign(el.style, styles);
        return el;
    }

    /**
     * A shorthand helper function for creating a div element.
     * @param styles An optional object of CSS styles to apply.
     * @returns The created HTMLDivElement.
     */
    private div(styles?: Partial<CSSStyleDeclaration>): HTMLElement {
        return this.el("div", styles);
    }

    /**
     * A helper function to create an SVG <text> element.
     * @returns The created SVGTextElement.
     */
    private svgText(
        text: string, x: number, y: number, fontSize: number, fill: string,
        anchor: "start" | "middle" | "end" = "middle", weight = "400"
    ): SVGTextElement {
        const t = document.createElementNS(this.svgNS, "text") as SVGTextElement;
        t.setAttribute("x",           x.toFixed(1));
        t.setAttribute("y",           y.toFixed(1));
        t.setAttribute("font-size",   String(fontSize));
        t.setAttribute("fill",        fill);
        t.setAttribute("text-anchor", anchor);
        t.setAttribute("font-weight", weight);
        t.setAttribute("font-family", "'Segoe UI', Tahoma, sans-serif");
        t.textContent = text;
        return t;
    }

    /**
     * This function is called by Power BI to get the formatting pane model,
     * which defines the options available in the formatting pane.
     * @returns The formatting model.
     */
    public getFormattingModel(): powerbi.visuals.FormattingModel {
        return this.formattingSettingsService.buildFormattingModel(this.formattingSettings);
    }
}
