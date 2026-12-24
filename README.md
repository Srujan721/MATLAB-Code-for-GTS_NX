# MATLAB Code for GTS NX

**Post-processing of MIDAS GTS NX time-history results of a tunnel lining: segregation of the lining elements, demand-to-capacity ratios and damage states**

The MATLAB live script in this repository reads the Excel exports of the beam-element forces of a tunnel lining from nonlinear time-history analyses in MIDAS GTS NX. For every element it finds the absolute maximum bending moment and shear force over the time history and the axial force at the same time step, interpolates the moment and shear capacity at that axial force from thrust–moment and thrust–shear capacity curves, and computes the demand-to-capacity ratio (DCR). The elements are then counted in five damage states, for each part of the lining and each result file.

## Contents

- [Files](#files)
- [Workflow](#workflow)
- [Requirements](#requirements)
- [Input files](#input-files)
- [Running the script](#running-the-script)
- [Output](#output)
- [Limitations](#limitations)
- [Use in publications](#use-in-publications)
- [How to cite](#how-to-cite)
- [Licence](#licence)
- [Contributing](#contributing)
- [Contact](#contact)

## Files

| File | Content |
| --- | --- |
| `GTSNX_Lining_DCR.mlx` | The live script (MATLAB R2023b). This is the reference version |
| `m_export/GTSNX_Lining_DCR.m` | The same code as a plain `.m` file, so that it can be read on GitHub |
| `LICENSE` | MIT License |
| `CITATION.cff`, `CONTRIBUTING.md` | How to cite the code, and how to contribute |

## Workflow

**Section 1, segregation of the lining elements (Excel, VBA).** For each result workbook in the current folder, the script starts Excel through ActiveX, adds two VBA macros to the workbook and runs them:

1. `EraseTextForAllWorksheets` removes the text from the header cells of row 1, from column D onwards, and keeps the element number of each column.
2. `SegregateDataAndRenameSheets` copies columns A to C and the element columns of each part of the lining to a sheet of its own. The original sheet keeps the crown lining and is renamed. The sheets are named after the file, without the word "Results", followed by a suffix:

| Sheet | Suffix | Part of the lining |
| --- | --- | --- |
| 1 | `CL` | Crown lining |
| 2 to 5 | `T1` to `T4` | Tapered walls 1 to 4 |
| 6 | `WLH` | Wall lining, heading |
| 7 | `WLB` | Wall lining, benching |
| 8 | `IL` | Invert lining |
| 9 | `SH` | Steel lining, heading |
| 10 | `SB` | Steel lining, benching |

The workbook is saved and Excel is closed. Only workbooks with one sheet named "Sheet1" are processed, so a workbook that has already been segregated is skipped when the script is run again.

**Section 2, DCR and damage states.** For each segregated workbook and each of its sheets:

1. Columns 1 to 3 and every second column from column 4 are kept; the last three rows (Min, Max, Abs Max of the GTS NX export) are taken as the summary rows.
2. In the remaining columns, every third column from column 4 holds the axial force, from column 5 the shear force and from column 6 the bending moment of an element.
3. For each element, the time step of the absolute maximum bending moment (and of the absolute maximum shear force) is found, and the axial force at that time step is taken, multiplied by −1 to change the sign convention of GTS NX (compression negative) to that of the capacity curves (compression positive).
4. The moment and shear capacities are interpolated linearly (`interp1`) on the capacity curves of that part of the lining at this axial force, and DCR = |demand| / capacity.
5. Each element is assigned a damage state:

| Damage state | DCR |
| --- | --- |
| None | DCR < 1.0 |
| Minor | 1.0 ≤ DCR < 1.5 |
| Moderate | 1.5 ≤ DCR < 2.5 |
| Extensive | 2.5 ≤ DCR < 3.5 |
| Collapse | DCR ≥ 3.5 |

The number of elements in each damage state is printed in the Command Window and written to the output file. The element numbers of the collapsed elements are only printed; the output file gives the DCR of every element.

## Requirements

- MATLAB. The live script was saved with R2023b. It uses `xlsread`, `xlsfinfo`, `sheetnames`, `writematrix`, `writetable` and `actxserver`; no toolbox is needed. An earlier release has not been tried.
- Windows with Microsoft Excel, because Section 1 controls Excel through ActiveX (COM).
- In Excel, File, Options, Trust Center, Trust Center Settings, Macro Settings: "Trust access to the VBA project object model" must be ticked, so that MATLAB can add the macros to the workbooks.

## Input files

All files are placed in one folder, together with the script:

- the result workbooks exported from GTS NX (`.xlsx`), one sheet named "Sheet1" each, with the time steps in rows, columns A to C before the element columns, and the summary rows Min, Max and Abs Max at the bottom. The file names must not contain "Output" or "Capacity";
- `0) Capacity_Curves.xlsx`, whose first sheet holds the capacity curves as pairs of columns (capacity, axial force), with the bending moment curves in rows 1 to 3 and the shear force curves in rows 9 to 21 of the numeric data that `xlsread` returns:

| Columns | Bending moment curve (rows 1 to 3) | Shear force curve (rows 9 to 21) |
| --- | --- | --- |
| 1 and 2 | Crown lining | Crown lining |
| 3 and 4 | Tapered wall 1 | Tapered walls 1 to 4, wall lining, invert lining |
| 5 and 6 | Tapered wall 2 | |
| 7 and 8 | Tapered wall 3 | Steel lining |
| 9 and 10 | Tapered wall 4 | |
| 11 and 12 | Wall lining and invert lining | |
| 13 and 14 | Steel lining | |

**Steel lining.** The script has no separate evaluation of the steel lining, because it was not needed for the papers. The condition `5<i<9` in Step 2.4 is true in MATLAB for every sheet after the fifth, so that sheets 9 and 10 (`SH`, `SB`) are also evaluated with the curves of the wall lining; their results are not to be used for a steel lining. Where a steel lining has to be evaluated, its curves go into columns 13 and 14 (bending moment) and columns 7 and 8 (shear force), and the condition is changed to `i>5 && i<9`.

The column ranges that `SegregateDataAndRenameSheets` copies to each sheet (for example `HX1:IC` and `JH1:JM` for tapered wall 1) are fixed in the script. They follow the element numbering of the GTS NX model for which the script was written, and must be changed in the VBA text of Section 1 for a model with another mesh.

## Running the script

1. Copy `GTSNX_Lining_DCR.mlx` into the folder with the input files.
2. In MATLAB, make this folder the current folder.
3. Type `GTSNX_Lining_DCR` in the Command Window. Section 1 segregates the workbooks; Section 2 computes the DCR and the damage states.

Section 1 uses the current folder and Section 2 the folder of the script, so the two have to be the same. Section 2 finds its folder with `mfilename('fullpath')`. When a live script is started with the Run button of the Live Editor, this function can return a temporary folder, and Section 2 then finds no result files; started by its name in the Command Window, the script finds the right folder.

## Output

For each result workbook, `<name>_Output.xlsx` is written to the same folder, with three sheets:

| Sheet | Content |
| --- | --- |
| `DCR_BM` | For each sheet of the result workbook, six rows: element number, row of the absolute maximum bending moment, absolute maximum bending moment (kN·m), axial force at that time step (kN), moment capacity (kN·m), DCR. One column per element; the sheets follow one another |
| `DCR_SF` | The same for the shear force (kN) |
| `Final_results` | Number of elements in each damage state for each part of the lining: bending moment from row 1, shear force from row 22 |

If the output file already exists, the new rows of `DCR_BM` and `DCR_SF` are added below the old ones. Delete or move the old output file before the script is run again.

## Limitations

- The column ranges of the segregation and the order of the sheets are those of one GTS NX model; see [Input files](#input-files).
- The row and column positions of the capacity curves are fixed in the script.
- The steel lining (sheets 9 and 10) is not evaluated separately; see [Input files](#input-files).
- Outside the range of axial force that a capacity curve covers, `interp1` returns NaN. The capacity and the DCR of such an element are blank in the output file, and the element is counted as Collapse.
- The time step of the maximum is found by an exact comparison with the Abs Max row of the export, so that row has to repeat a value of its column.
- `xlsread` and `xlsfinfo` are not recommended for new code by MathWorks; they still run in R2023b.
- Excel is started once for every workbook. An error in Section 1 is not reported (`try` without `catch`): the script goes on with the next workbook, and the Excel process of the failed one may remain open.

## Use in publications

The second paper below gives this repository as its Online Resource 3, the MATLAB code for the damage states of the final lining from the GTS NX time-history results. The first paper describes the same processing of its time-history results with a customized MATLAB code.

1. Chalavadi, S., Singh, Y. and Singh, M. (2026). Seismic Fragility Analysis of Rock Tunnels Using Multi-Stripe Analysis. *Rock Mechanics and Rock Engineering*, 59(10), 11785–11811. https://doi.org/10.1007/s00603-026-05375-5
2. Chalavadi, S., Singh, Y. and Singh, M. (2026). Effect of Topographic Amplification on Seismic Vulnerability of Mountain Tunnels Using Multi-stripe Analysis. *Rock Mechanics and Rock Engineering*, 59(11), 13519–13544. https://doi.org/10.1007/s00603-026-05416-z

In both papers the damage states are defined by the ratio of bending moment demand to capacity, *M*<sub>d</sub>/*M*<sub>c</sub>, with the limits of Argyroudis and Pitilakis (2012) that the script uses. The fragility curves themselves are fitted outside this script.

## How to cite

Please cite the paper whose method you use, and the repository:

> Chalavadi, S. (2026). *MATLAB Code for GTS NX: post-processing of tunnel lining forces for demand-to-capacity ratios and damage states*. https://github.com/Srujan721/MATLAB-Code-for-GTS_NX

The same data are in [CITATION.cff](CITATION.cff).

## Reference

Argyroudis, S.A. and Pitilakis, K.D. (2012). Seismic fragility curves of shallow tunnels in alluvial deposits. *Soil Dynamics and Earthquake Engineering*, 35, 1–12.

## Licence

[MIT License](LICENSE), © 2025 Sai Srujan Kumar Chalavadi. Anyone may use, change, reproduce and publish the code, on the condition that the copyright notice and the licence text are kept in every copy and in every substantial part of it. The code comes without warranty.

Work that uses the code or its results, such as a paper, a thesis or a report, should credit it by citing the repository and the paper whose method it follows; see [How to cite](#how-to-cite).

## Contributing

Questions and problems are welcome as [Issues](https://github.com/Srujan721/MATLAB-Code-for-GTS_NX/issues), and changes as pull requests from a fork; see [CONTRIBUTING.md](CONTRIBUTING.md).

## Contact

Questions and problems: [Issues](https://github.com/Srujan721/MATLAB-Code-for-GTS_NX/issues) of this repository. Web page of the author: https://srujan721.github.io/
