# Contributing

Questions, problems and proposed changes are welcome.

## Reporting a problem

Open an [issue](https://github.com/Srujan721/MATLAB-Code-for-GTS_NX/issues) and give the MATLAB and Excel versions, the step of the script at which the problem occurs, the message shown in the Command Window, and, where possible, the layout of the GTS NX export (number of elements and columns) without confidential project data.

## Proposing a change

1. Fork the repository on GitHub and create a branch in the fork.
2. Change the live script `GTSNX_Lining_DCR.mlx`, and export it again to `m_export/GTSNX_Lining_DCR.m` (Save, Export to, MATLAB code), so that both contain the same code.
3. Run the script on a set of results whose damage states are known, and compare the output files before and after the change.
4. Open a pull request against `main` and state what changes in the results, if anything.

Contributions are accepted under the [MIT License](LICENSE) of this repository.
