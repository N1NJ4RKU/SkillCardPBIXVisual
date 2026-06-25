# Project Handover: Skills Matrix Card Power BI Visual

## 1. Project Overview

This project is a Power BI custom visual named "Skills Matrix Card". It's designed to display a "baseball-card" style skills matrix for an individual. The visual is built using TypeScript and the Power BI visuals API.

Key features include:
- A skills matrix that groups expertise into discipline swimlanes.
- Proficiency score overlays.
- A radar chart for a graphical overview of skills.
- High customizability through Power BI's formatting options.

The visual is currently at version 2.0.0.

## 2. Technology Stack

- **Power BI Visuals API**: The foundation of the project, enabling integration with Power BI.
- **TypeScript**: The primary programming language used.
- **D3.js**: Used for creating the radar chart visualization.
- **powerbi-visuals-tools**: The command-line tool used for creating, building, and packaging the visual.
- **npm**: Used for package management.

## 3. Project Structure

- `src/visual.ts`: The main source file containing the visual's logic. This is where the data is processed and the visual is rendered.
- `src/settings.ts`: Defines the customizable settings for the visual that appear in the Power BI formatting pane.
- `style/visual.less`: Contains the styles for the visual.
- `pbiviz.json`: The manifest file for the custom visual. It defines metadata like the visual's name, version, and data roles.
- `package.json`: Defines the project's dependencies and scripts.
- `tsconfig.json`: The TypeScript configuration file.

## 4. Build and Deployment

To build and package the visual, follow these steps:

1. **Install dependencies**:
   ```
   npm install
   ```

2. **Package the visual**:
   ```
   pbiviz package
   ```

This will create a `.pbiviz` file in the `dist` folder. This file can then be imported into a Power BI report.

To run the visual in development mode, use:
```
pbiviz start
```

## 5. Key Logic and Implementation Details

### Data Model and `HARDCODED_TAXONOMY`

A critical aspect of this visual is the `HARDCODED_TAXONOMY` constant defined in `src/visual.ts`. This array defines the structure of the skills matrix, including the disciplines and expertise areas. The visual's rendering is based on this hardcoded structure, not on the raw data passed in from Power BI.

The data from Power BI is mapped to this taxonomy. The `parseData` function in `src/visual.ts` handles this logic. It normalizes the incoming data and matches it against the hardcoded taxonomy.

### Proficiency Scoring

The visual uses a weighting system for proficiency levels, defined in the `PROFICIENCY_WEIGHTS` constant. The scores are calculated based on these weights and then capped to a maximum value (`MAX_SCORE`).

### Rendering

The visual is rendered using a combination of HTML and SVG. The `renderFull` function orchestrates the rendering of the different components:
- The header, showing the person's name and an avatar.
- A KPI section, displaying certificate counts.
- The radar chart, built using the `buildRadar` function.
- A legend for the disciplines and proficiency levels.

The `buildRadar` function is the most complex rendering piece. It calculates the positions of the points on the radar chart and draws the chart using SVG elements.

## 6. Next Steps & Recommendations

### Refactor `HARDCODED_TAXONOMY`

The hardcoded taxonomy is a major limitation. A future improvement would be to make this data-driven. This would involve:
- Adding a new data role for the taxonomy.
- Updating the `parseData` function to use the data from this new role instead of the hardcoded constant.

This would make the visual much more flexible and reusable.

### Improve Error Handling

The visual currently has basic error handling. For example, if the data is not in the expected format, it may not render correctly. Improving the error handling and providing more informative messages to the user would be beneficial.

### Code Cleanup

The `visual.ts` file is quite large and could be broken down into smaller, more manageable modules. For example, the radar chart logic could be extracted into its own file. This would improve the readability and maintainability of the code.
