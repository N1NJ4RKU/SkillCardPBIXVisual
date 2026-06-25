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
'use strict';

import { formattingSettings } from 'powerbi-visuals-utils-formattingmodel';
import powerbi from "powerbi-visuals-api";

// Aliases for shorter, more modern typings
import FormattingSettingsCard = formattingSettings.SimpleCard;
import FormattingSettingsSlice = formattingSettings.Slice;
import FormattingSettingsModel = formattingSettings.Model;

// Manually define the discipline names to avoid a circular dependency with visual.ts
const uniqueDisciplines = [
    "Detection Engineering and Threat Hunting",
    "Security Research and Pen-testing",
    "Threat Intelligence and MA/RE",
    "Cyber Infrastructure and Governance"
];
const defaultColors = ['#1A5E6E', '#ED3D1A', '#6E3D82', '#2D5016'];

const expertiseNames = {
    e1: "Security Monitoring & Detection Engineering",
    e2: "Threat Hunting & Investigation",
    e3: "Digital Forensics & Incident Response",
    e4: "Vulnerability Research & Exploit Development",
    e5: "Security Product Research & Tools Development",
    e6: "Penetration Testing & Red Teaming",
    e7: "Malware Analysis & Reverse Engineering",
    e8: "Technical Collection & Sensor Development",
    e9: "Technical Research & Analysis",
    e10: "Range Environment Setup, Automation & Instrumentation",
    e11: "Network Defence & Cybersecurity Hardening",
    e12: "Audit & Governance",
};

/**
 * Defines settings for the main card display.
 */
class CardSettings extends FormattingSettingsCard {
  public showPersonName = new formattingSettings.ToggleSwitch({
    name: 'showPersonName',
    displayName: 'Show Person Name',
    value: true,
  });

  name: string = 'card';
  displayName: string = 'Card';
  slices: Array<FormattingSettingsSlice> = [this.showPersonName];
}

/**
 * Defines settings for the header section of the visual.
 */
class HeaderSettings extends FormattingSettingsCard {
  public nameFontSize = new formattingSettings.NumUpDown({ name: 'nameFontSize', displayName: 'Name Font Size (px)', value: 15 });
  public subtitleFontSize = new formattingSettings.NumUpDown({ name: 'subtitleFontSize', displayName: 'Subtitle Font Size (px)', value: 11 });
  public avatarBackgroundColor = new formattingSettings.ColorPicker({ name: 'avatarBackgroundColor', displayName: 'Avatar Background Color', value: { value: '#1A3A5C' } });
  public avatarFontColor = new formattingSettings.ColorPicker({ name: 'avatarFontColor', displayName: 'Avatar Font Color', value: { value: '#FFFFFF' } });

  name: string = 'header';
  displayName: string = 'Header';
  slices: Array<FormattingSettingsSlice> = [this.nameFontSize, this.subtitleFontSize, this.avatarBackgroundColor, this.avatarFontColor];
}

/**
 * Defines settings for the Key Performance Indicator (KPI) grid.
 */
class KPISettings extends FormattingSettingsCard {
  public backgroundColor = new formattingSettings.ColorPicker({ name: 'backgroundColor', displayName: 'Background Color', value: { value: '#41A4FF' } });
  public valueFontSize = new formattingSettings.NumUpDown({ name: 'valueFontSize', displayName: 'Value Font Size (px)', value: 18 });
  public valueFontColor = new formattingSettings.ColorPicker({ name: 'valueFontColor', displayName: 'Value Font Color', value: { value: '#FFFFFF' } });
  public labelFontSize = new formattingSettings.NumUpDown({ name: 'labelFontSize', displayName: 'Label Font Size (px)', value: 10 });
  public labelFontColor = new formattingSettings.ColorPicker({ name: 'labelFontColor', displayName: 'Label Font Color', value: { value: '#ffffff' } });

  name: string = 'kpi';
  displayName: string = 'KPI';
  slices: Array<FormattingSettingsSlice> = [this.backgroundColor, this.valueFontSize, this.valueFontColor, this.labelFontSize, this.labelFontColor];
}

/**
 * Defines settings for the geometry of the radar chart.
 */
class GeometrySettings extends FormattingSettingsCard {
  public radarSizeRatio = new formattingSettings.NumUpDown({ name: 'radarSizeRatio', displayName: 'Radar Size Ratio', value: 0.7 });
  public sectorGap = new formattingSettings.NumUpDown({ name: 'sectorGap', displayName: 'Sector Gap (Degrees)', value: 4 });
  public arcInnerRatio = new formattingSettings.NumUpDown({ name: 'arcInnerRatio', displayName: 'Arc Inner Ratio', value: 1.1 });
  public arcOuterRatio = new formattingSettings.NumUpDown({ name: 'arcOuterRatio', displayName: 'Arc Outer Ratio', value: 1.23 });
  public labelRatio = new formattingSettings.NumUpDown({ name: 'labelRatio', displayName: 'Label Ratio', value: 1.34 });

  name: string = 'geometry';
  displayName: string = 'Radar Geometry';
  slices: Array<FormattingSettingsSlice> = [this.radarSizeRatio, this.sectorGap, this.arcInnerRatio, this.arcOuterRatio, this.labelRatio];
}

/**
 * Defines style settings for the static elements of the radar chart.
 */
class RadarStyleSettings extends FormattingSettingsCard {
  public ringsColor = new formattingSettings.ColorPicker({ name: 'ringsColor', displayName: 'Rings Color', value: { value: '#E0E0E0' } });
  public ringsStrokeWidth = new formattingSettings.NumUpDown({ name: 'ringsStrokeWidth', displayName: 'Rings Stroke Width (px)', value: 0.5 });
  public axisColor = new formattingSettings.ColorPicker({ name: 'axisColor', displayName: 'Axis Color', value: { value: '#E0E0E0' } });
  public axisStrokeWidth = new formattingSettings.NumUpDown({ name: 'axisStrokeWidth', displayName: 'Axis Stroke Width (px)', value: 0.5 });

  name: string = 'radarStyle';
  displayName: string = 'Radar Style';
  slices: Array<FormattingSettingsSlice> = [this.ringsColor, this.ringsStrokeWidth, this.axisColor, this.axisStrokeWidth];
}

/**
 * Defines settings for the dynamic, data-driven elements of the chart.
 */
class PolygonAndDotsSettings extends FormattingSettingsCard {
  public polygonFillOpacity = new formattingSettings.NumUpDown({ name: 'polygonFillOpacity', displayName: 'Polygon Fill Opacity', value: 0.25 });
  public polygonStrokeWidth = new formattingSettings.NumUpDown({ name: 'polygonStrokeWidth', displayName: 'Polygon Stroke Width (px)', value: 1.5 });
  public dotRadius = new formattingSettings.NumUpDown({ name: 'dotRadius', displayName: 'Dot Radius (px)', value: 4 });
  public dotStrokeWidth = new formattingSettings.NumUpDown({ name: 'dotStrokeWidth', displayName: 'Dot Stroke Width (px)', value: 1.5 });

  name: string = 'polygonAndDots';
  displayName: string = 'Polygon & Dots';
  slices: Array<FormattingSettingsSlice> = [this.polygonFillOpacity, this.polygonStrokeWidth, this.dotRadius, this.dotStrokeWidth];
}

/**
 * Defines color and name settings for the disciplines.
 */
class DisciplineSettings extends FormattingSettingsCard {
    name: string = 'discipline';
    displayName: string = 'Discipline';

    public disciplineName_0 = new formattingSettings.TextInput({ name: "disciplineName_0", displayName: "Discipline 1 Name", value: uniqueDisciplines[0], placeholder: "Enter name" });
    public disciplineColor_0 = new formattingSettings.ColorPicker({ name: "disciplineColor_0", displayName: "Discipline 1 Color", value: { value: defaultColors[0] } });
    public disciplineName_1 = new formattingSettings.TextInput({ name: "disciplineName_1", displayName: "Discipline 2 Name", value: uniqueDisciplines[1], placeholder: "Enter name" });
    public disciplineColor_1 = new formattingSettings.ColorPicker({ name: "disciplineColor_1", displayName: "Discipline 2 Color", value: { value: defaultColors[1] } });
    public disciplineName_2 = new formattingSettings.TextInput({ name: "disciplineName_2", displayName: "Discipline 3 Name", value: uniqueDisciplines[2], placeholder: "Enter name" });
    public disciplineColor_2 = new formattingSettings.ColorPicker({ name: "disciplineColor_2", displayName: "Discipline 3 Color", value: { value: defaultColors[2] } });
    public disciplineName_3 = new formattingSettings.TextInput({ name: "disciplineName_3", displayName: "Discipline 4 Name", value: uniqueDisciplines[3], placeholder: "Enter name" });
    public disciplineColor_3 = new formattingSettings.ColorPicker({ name: "disciplineColor_3", displayName: "Discipline 4 Color", value: { value: defaultColors[3] } });

    slices: Array<FormattingSettingsSlice> = [ this.disciplineName_0, this.disciplineColor_0, this.disciplineName_1, this.disciplineColor_1, this.disciplineName_2, this.disciplineColor_2, this.disciplineName_3, this.disciplineColor_3 ];
}

/**
 * Defines settings related to proficiency levels, including score thresholds and colors.
 */
class ProficiencySettings extends FormattingSettingsCard {
  public scoreThresholdMaster = new formattingSettings.NumUpDown({ name: 'scoreThresholdMaster', displayName: 'Score Threshold Master (%)', value: 75 });
  public scoreThresholdAdvance = new formattingSettings.NumUpDown({ name: 'scoreThresholdAdvance', displayName: 'Score Threshold Advance (%)', value: 40 });
  public colorMaster = new formattingSettings.ColorPicker({ name: 'colorMaster', displayName: 'Master Color', value: { value: '#1A5C8A' } });
  public colorAdvance = new formattingSettings.ColorPicker({ name: 'colorAdvance', displayName: 'Advance Color', value: { value: '#4A90C4' } });
  public colorIntermediate = new formattingSettings.ColorPicker({ name: 'colorIntermediate', displayName: 'Intermediate Color', value: { value: '#B8D4E8' } });
  public colorNone = new formattingSettings.ColorPicker({ name: 'colorNone', displayName: 'No Data Color', value: { value: '#E0E0E0' } });

  name: string = 'proficiency';
  displayName: string = 'Proficiency';
  slices: Array<FormattingSettingsSlice> = [ this.scoreThresholdMaster, this.scoreThresholdAdvance, this.colorMaster, this.colorAdvance, this.colorIntermediate, this.colorNone ];
}

/**
 * Defines settings for the visual's legend.
 */
class LegendSettings extends FormattingSettingsCard {
  public show = new formattingSettings.ToggleSwitch({ name: 'show', displayName: 'Show Legend', value: true });

  name: string = 'legend';
  displayName: string = 'Legend';
  slices: Array<FormattingSettingsSlice> = [this.show];
}

// --- PROFILE SETTINGS --- //

class Profile1Settings extends FormattingSettingsCard {
    name: string = "profile1";
    displayName: string = "Profile 1";
    public profileName = new formattingSettings.TextInput({ name: "profileName", displayName: "Profile Name", value: "Profile 1", placeholder: "Enter profile name" });
    public score_1 = new formattingSettings.NumUpDown({ name: "score_1", displayName: expertiseNames.e1, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_2 = new formattingSettings.NumUpDown({ name: "score_2", displayName: expertiseNames.e2, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_3 = new formattingSettings.NumUpDown({ name: "score_3", displayName: expertiseNames.e3, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_4 = new formattingSettings.NumUpDown({ name: "score_4", displayName: expertiseNames.e4, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_5 = new formattingSettings.NumUpDown({ name: "score_5", displayName: expertiseNames.e5, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_6 = new formattingSettings.NumUpDown({ name: "score_6", displayName: expertiseNames.e6, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_7 = new formattingSettings.NumUpDown({ name: "score_7", displayName: expertiseNames.e7, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_8 = new formattingSettings.NumUpDown({ name: "score_8", displayName: expertiseNames.e8, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_9 = new formattingSettings.NumUpDown({ name: "score_9", displayName: expertiseNames.e9, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_10 = new formattingSettings.NumUpDown({ name: "score_10", displayName: expertiseNames.e10, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_11 = new formattingSettings.NumUpDown({ name: "score_11", displayName: expertiseNames.e11, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_12 = new formattingSettings.NumUpDown({ name: "score_12", displayName: expertiseNames.e12, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    slices: Array<FormattingSettingsSlice> = [ this.profileName, this.score_1, this.score_2, this.score_3, this.score_4, this.score_5, this.score_6, this.score_7, this.score_8, this.score_9, this.score_10, this.score_11, this.score_12 ];
}

class Profile2Settings extends FormattingSettingsCard {
    name: string = "profile2";
    displayName: string = "Profile 2";
    public profileName = new formattingSettings.TextInput({ name: "profileName", displayName: "Profile Name", value: "Profile 2", placeholder: "Enter profile name" });
    public score_1 = new formattingSettings.NumUpDown({ name: "score_1", displayName: expertiseNames.e1, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_2 = new formattingSettings.NumUpDown({ name: "score_2", displayName: expertiseNames.e2, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_3 = new formattingSettings.NumUpDown({ name: "score_3", displayName: expertiseNames.e3, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_4 = new formattingSettings.NumUpDown({ name: "score_4", displayName: expertiseNames.e4, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_5 = new formattingSettings.NumUpDown({ name: "score_5", displayName: expertiseNames.e5, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_6 = new formattingSettings.NumUpDown({ name: "score_6", displayName: expertiseNames.e6, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_7 = new formattingSettings.NumUpDown({ name: "score_7", displayName: expertiseNames.e7, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_8 = new formattingSettings.NumUpDown({ name: "score_8", displayName: expertiseNames.e8, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_9 = new formattingSettings.NumUpDown({ name: "score_9", displayName: expertiseNames.e9, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_10 = new formattingSettings.NumUpDown({ name: "score_10", displayName: expertiseNames.e10, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_11 = new formattingSettings.NumUpDown({ name: "score_11", displayName: expertiseNames.e11, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_12 = new formattingSettings.NumUpDown({ name: "score_12", displayName: expertiseNames.e12, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    slices: Array<FormattingSettingsSlice> = [ this.profileName, this.score_1, this.score_2, this.score_3, this.score_4, this.score_5, this.score_6, this.score_7, this.score_8, this.score_9, this.score_10, this.score_11, this.score_12 ];
}

class Profile3Settings extends FormattingSettingsCard {
    name: string = "profile3";
    displayName: string = "Profile 3";
    public profileName = new formattingSettings.TextInput({ name: "profileName", displayName: "Profile Name", value: "Profile 3", placeholder: "Enter profile name" });
    public score_1 = new formattingSettings.NumUpDown({ name: "score_1", displayName: expertiseNames.e1, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_2 = new formattingSettings.NumUpDown({ name: "score_2", displayName: expertiseNames.e2, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_3 = new formattingSettings.NumUpDown({ name: "score_3", displayName: expertiseNames.e3, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_4 = new formattingSettings.NumUpDown({ name: "score_4", displayName: expertiseNames.e4, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_5 = new formattingSettings.NumUpDown({ name: "score_5", displayName: expertiseNames.e5, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_6 = new formattingSettings.NumUpDown({ name: "score_6", displayName: expertiseNames.e6, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_7 = new formattingSettings.NumUpDown({ name: "score_7", displayName: expertiseNames.e7, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_8 = new formattingSettings.NumUpDown({ name: "score_8", displayName: expertiseNames.e8, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_9 = new formattingSettings.NumUpDown({ name: "score_9", displayName: expertiseNames.e9, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_10 = new formattingSettings.NumUpDown({ name: "score_10", displayName: expertiseNames.e10, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_11 = new formattingSettings.NumUpDown({ name: "score_11", displayName: expertiseNames.e11, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    public score_12 = new formattingSettings.NumUpDown({ name: "score_12", displayName: expertiseNames.e12, value: 1, options: { minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 }, maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 6 } } });
    slices: Array<FormattingSettingsSlice> = [ this.profileName, this.score_1, this.score_2, this.score_3, this.score_4, this.score_5, this.score_6, this.score_7, this.score_8, this.score_9, this.score_10, this.score_11, this.score_12 ];
}


/**
 * Defines settings for the leader profile overlay feature.
 */
class OverlaySettings extends FormattingSettingsCard {
  public showOverlay = new formattingSettings.ToggleSwitch({ 
      name: "showOverlay", 
      displayName: "Show Overlay", 
      value: false 
  });
  public profileSelection = new formattingSettings.NumUpDown({
      name: "profileSelection",
      displayName: "Select Profile (1, 2, or 3)",
      value: 1,
      options: {
          minValue: { type: powerbi.visuals.ValidatorType.Min, value: 1 },
          maxValue: { type: powerbi.visuals.ValidatorType.Max, value: 3 }
      }
  });
  public overlayColor = new formattingSettings.ColorPicker({ 
      name: "overlayColor", 
      displayName: "Overlay Color", 
      value: { value: '#FF0000' } 
  });
  public overlayStrokeWidth = new formattingSettings.NumUpDown({ 
      name: 'overlayStrokeWidth', 
      displayName: 'Overlay Stroke Width (px)', 
      value: 2 
  });
  public overlayFillOpacity = new formattingSettings.NumUpDown({ 
      name: 'overlayFillOpacity', 
      displayName: 'Overlay Fill Opacity', 
      value: 0.15 
  });

  name: string = "overlay";
  displayName: string = "Leader Overlay";
  slices: Array<FormattingSettingsSlice> = [
      this.showOverlay, 
      this.profileSelection, 
      this.overlayColor, 
      this.overlayStrokeWidth, 
      this.overlayFillOpacity
  ];
}

/**
 * Top-level class that aggregates all formatting cards for the visual.
 */
export class VisualSettings extends FormattingSettingsModel {
  public card = new CardSettings();
  public header = new HeaderSettings();
  public kpi = new KPISettings();
  public geometry = new GeometrySettings();
  public radarStyle = new RadarStyleSettings();
  public polygonAndDots = new PolygonAndDotsSettings();
  public discipline = new DisciplineSettings();
  public proficiency = new ProficiencySettings();
  public legend = new LegendSettings();
  public overlay = new OverlaySettings();
  public profile1 = new Profile1Settings();
  public profile2 = new Profile2Settings();
  public profile3 = new Profile3Settings();

  public cards: FormattingSettingsCard[] = [
    this.card, this.header, this.kpi, this.geometry, this.radarStyle, 
    this.polygonAndDots, this.discipline, this.proficiency, this.legend, 
    this.overlay, this.profile1, this.profile2, this.profile3
  ];
}
