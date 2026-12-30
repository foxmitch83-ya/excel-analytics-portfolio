# Planetary Measurements and Classification

Portfolio project

## Business question

Which star systems could host a potentially habitable planet, based on stellar properties, planetary size and composition, orbital conditions, temperature, and exposure to light?

## Tools

Microsoft Excel (formulas, structured tables, charts, cell formatting) with VBA

## Model breakdown

- **Stellar distance and energy:** Converts stellar parallax into distance in light-years, meters, and astronomical units. Calculates luminosity and solar luminosity from flux, stellar temperature from peak wavelength using Wien's law, and stellar mass, radius, and lifetime.
- **Planet measurements:** Estimates planet radius from brightness drop, radial velocity from spectral line shift, and orbital radius from orbital period using Kepler's third law. Also calculates mass, volume, density, surface area, incident flux, and effective temperature adjusted for albedo.
- **Habitability:** Provides reference conditions for life, including an ideal temperature range of 273 K to 313 K (0°C to 40°C), Earth's average temperature, greenhouse-effect assumptions, atmospheric filtering, and the essential chemical elements needed for life. Checklists separate the elements associated with life from those that make up a planet, alongside diagrams of stellar classification and planetary composition.
- **Star classes:** Covers spectral classes O, B, A, F, G, K, and M, with colors, temperatures, and characteristics. Compares supergiants, giants, blue giants, yellow main-sequence stars, red dwarfs, and white dwarfs by temperature, luminosity, mass, and lifetime, including a Hertzsprung-Russell diagram.
- **Planet types:** Compares terrestrial planets, gas giants, and ice giants by composition, density, size, and examples from the Solar System, with density ranges for reference.
- **Light spectrum:** Breaks down ultraviolet, visible, infrared, and microwave wavelengths and notes the role of ultraviolet light in the chemistry of life and the atmosphere's filtering of radiation.
- **Unit conversions:** Includes conversions between Fahrenheit, Celsius, and Kelvin, and between temperature, wavelength, and flux.

## Skills shown

- Linked more than 30 analysis columns across 31 named and placeholder systems with a chain of calculations.
- Used inverse-square, Wien's displacement, Stefan-Boltzmann, and Kepler's third law calculations.
- Organized data and reference material into structured tables and added a dedicated chart sheet comparing multiple series.
- Used color coding to distinguish inputs, calculated values, unit conversions, and highlighted systems.
- Added VBA macros for converting formula references to absolute references, locking and protecting formulas, and unlocking cells.

## Files

- `Planetary_Measurements_and_Classification.xlsx`: the workbook (saved without macros)
- `vba/`: macro source code, readable without Excel
  - `Module2.bas`: converts all formula references on the active sheet to absolute references
  - `Module3.bas`, `Module4.bas`: makes selected formulas absolute, locks and hides them, and protects the sheet
  - `Module5.bas`: worksheet change handler written for an earlier input layout; calculates stellar and planetary values when inputs change
  - `Module6.bas`: unlocks cells while preserving formulas
- `data/`: every worksheet and the chart sheet's source data exported to CSV (calculated values)
- `screenshots/`: previews of key sections

## Worksheets

- Habitability Model: star and planet calculations, habitability references, star classes, planet types, light spectrum, and unit conversions
- Comparison Chart: bar chart based on columns S through AP of Habitability Model

## Screenshots

![habitability model overview](screenshots/habitability_model_overview.png)

![planetary measurements](screenshots/planetary_measurements.png)

![light spectrum and star types](screenshots/conversions_and_spectrum.png)

![stellar classification](screenshots/stellar_classification.png)

![planet types](screenshots/planet_types_and_elements.png)

## Restoring the macros

1. Open `Planetary_Measurements_and_Classification.xlsx` in desktop Excel and use File > Save As to save it as an Excel Macro-Enabled Workbook (`.xlsm`).
2. Open the VBA editor with Alt+F11. Select the workbook and choose File > Import File to import the desired `.bas` files from `vba/`.
3. Save the `.xlsm` file and run the macros from Developer > Macros, or Alt+F8.

The protection macros use a placeholder password; replace it before running them, and work on a copy because they convert formula references to absolute references. To use `Module5.bas`, copy its `Worksheet_Change` procedure into the relevant worksheet's code module in the VBA editor and adjust its column layout to match that sheet, since it was written for an earlier layout.

## Notes

- The data is sample data used to demonstrate the analysis.
- Some rows have missing or zero inputs and therefore show `#DIV/0!` or `#VALUE!` results.
- Screenshots were rendered with LibreOffice from copies adjusted for readability, including column widths, number formats, and hidden rows or columns.

[Back to portfolio](../README.md)
