% GTSNX_Lining_DCR.m
% Text copy of GTSNX_Lining_DCR.mlx, exported so that the code can be read on GitHub.
% The live script is the reference version; both contain the same code.
% Post-processing of MIDAS GTS NX time-history results of a tunnel lining:
% segregation of the lining elements (Section 1) and demand-to-capacity ratios
% and damage states (Section 2). See README.md.
% Copyright (c) 2025 Sai Srujan Kumar Chalavadi. MIT License, see LICENSE.

%% SECTION 1: PRE-PROCESSING AND VBA MACRO INTEGRATION
% Processes every GTS NX result workbook (.xlsx) in the current folder: adds two VBA macros to the workbook, runs them, and saves and closes it. Excel is started and closed for each file.
clear all
clc

%% Step 1: Initialize Folder Path and Get All Excel Files
% The folder of the result files is the current working folder.
folderPath = pwd;

% Get a list of all Excel files in the folder
% Creates a structure array containing file information
excelFiles = dir(fullfile(folderPath, '*.xlsx'));

%% Step 2: Define VBA Macro Codes
% VBA macro 1 (EraseTextForAllWorksheets): in every worksheet, removes the text from the header cells of row 1 from column D onwards and keeps the element numbers of the tunnel lining.
vbaCode1 = [
    'Sub EraseTextForAllWorksheets()' char(10), ...
    '    Dim ws As Worksheet' char(10), ...
    '    Dim cell As Range' char(10), ...
    '    Dim extractedNumber As Double' char(10), ...
    '    Application.DisplayAlerts = False' char(10), ...
    '    For Each ws In ThisWorkbook.Worksheets' char(10), ...
    '        ws.Cells.Unmerge' char(10),...
    '        For Each cell In ws.Range("D1", ws.Cells(1, ws.Columns.Count).End(xlToLeft))' char(10), ...
    '            Dim nodeIndex As Integer' char(10), ...
    '            nodeIndex = InStr(cell.Value, "Node")' char(10), ...
    '            If nodeIndex > 0 Then' char(10), ...
    '                cell.Value = Left(cell.Value, nodeIndex - 1)' char(10), ...
    '            End If' char(10), ...
    '            cell.Value = Replace(cell.Value, "Elem:", "")' char(10), ...
    '            cell.Value = Trim(cell.Value)' char(10), ...
    '            extractedNumber = ExtractNumber(cell.Value)' char(10), ...
    '            If extractedNumber > 2 Then' char(10), ...
    '                cell.Value = extractedNumber' char(10), ...
    '                cell.NumberFormat = "General"' char(10), ...
    '            Else' char(10), ...
    '                cell.ClearContents' char(10), ...
    '            End If' char(10), ...
    '        Next cell' char(10), ...
    '    Next ws' char(10), ...
    '    Application.DisplayAlerts = True' char(10), ...
    'End Sub' char(10), ...
    'Function ExtractNumber(text As String) As Double' char(10), ...
    '    Dim result As String' char(10), ...
    '    Dim i As Integer' char(10), ...
    '    For i = 1 To Len(text)' char(10), ...
    '        If IsNumeric(Mid(text, i, 1)) Or Mid(text, i, 1) = "." Then' char(10), ...
    '            result = result & Mid(text, i, 1)' char(10), ...
    '        End If' char(10), ...
    '    Next i' char(10), ...
    '    If Len(result) > 0 Then' char(10), ...
    '        ExtractNumber = CDbl(result)' char(10), ...
    '    Else' char(10), ...
    '        ExtractNumber = 0' char(10), ...
    '    End If' char(10), ...
    'End Function'
    ];

% VBA Code 2: Segregates data into different sheets based on tunnel lining elements size
% Creates new worksheets for different tunnel sections
vbaCode2 = [
    'Sub SegregateDataAndRenameSheets()' char(10), ...
    '    Dim wsMain As Worksheet' char(10), ...
    '    Dim ws2 As Worksheet, ws3 As Worksheet, ws4 As Worksheet' char(10), ...
    '    Dim ws5 As Worksheet, ws6 As Worksheet' char(10), ...
    '    Dim ws7 As Worksheet, ws8 As Worksheet' char(10), ...
    '    Dim ws9 As Worksheet, ws10 As Worksheet' char(10), ...
    '    Dim lastRow As Long' char(10), ...
    '    Dim fileName As String' char(10), ...
    '    Set wsMain = ThisWorkbook.Sheets("Sheet1")' char(10), ...
    '    fileName = Left(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1)' char(10), ...
    '    fileName = Replace(fileName, "Results", "")' char(10), ...
    '    Set ws2 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws2.Name = fileName & "T1"' char(10), ...
    '    Set ws3 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws3.Name = fileName & "T2"' char(10), ...
    '    Set ws4 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws4.Name = fileName & "T3"' char(10), ...
    '    Set ws5 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws5.Name = fileName & "T4"' char(10), ...
    '    Set ws6 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws6.Name = fileName & "WLH"' char(10), ...
    '    Set ws7 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws7.Name = fileName & "WLB"' char(10), ...
    '    Set ws8 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws8.Name = fileName & "IL"' char(10), ...
    '    Set ws9 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws9.Name = fileName & "SH"' char(10), ...
    '    Set ws10 = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))' char(10), ...
    '    ws10.Name = fileName & "SB"' char(10), ...
    '    lastRow = wsMain.Cells(wsMain.Rows.Count, "A").End(xlUp).Row' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws2.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws3.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws4.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws5.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws6.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws7.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws8.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws9.Cells(1, 1)' char(10), ...
    '    wsMain.Range("A1:C" & lastRow).Copy ws10.Cells(1, 1)' char(10), ...
    '    wsMain.Range("HX1:IC" & lastRow).Copy ws2.Cells(1, 4)' char(10), ...
    '    wsMain.Range("JH1:JM" & lastRow).Copy ws2.Cells(1, 10)' char(10), ...
    '    wsMain.Range("HR1:HW" & lastRow).Copy ws3.Cells(1, 4)' char(10), ...
    '    wsMain.Range("IJ1:IO" & lastRow).Copy ws3.Cells(1, 10)' char(10), ...
    '    wsMain.Range("HL1:HQ" & lastRow).Copy ws4.Cells(1, 4)' char(10), ...
    '    wsMain.Range("JB1:JG" & lastRow).Copy ws4.Cells(1, 10)' char(10), ...
    '    wsMain.Range("ID1:II" & lastRow).Copy ws5.Cells(1, 4)' char(10), ...
    '    wsMain.Range("IP1:IU" & lastRow).Copy ws5.Cells(1, 10)' char(10), ...
    '    wsMain.Range("HF1:HK" & lastRow).Copy ws6.Cells(1, 4)' char(10), ...
    '    wsMain.Range("IV1:JA" & lastRow).Copy ws6.Cells(1, 10)' char(10), ...
    '    wsMain.Range("JN1:LU" & lastRow).Copy ws6.Cells(1, 16)' char(10), ...
    '    wsMain.Range("LV1:PY" & lastRow).Copy ws7.Cells(1, 4)' char(10), ...
    '    wsMain.Range("PZ1:VS" & lastRow).Copy ws8.Cells(1, 4)' char(10), ...
    '    wsMain.Range("WL1:AJO" & lastRow).Copy ws9.Cells(1, 4)' char(10), ...
    '    wsMain.Range("AJP1:ATS" & lastRow).Copy ws10.Cells(1, 4)' char(10), ...
    '    wsMain.Range("HF1:ATS" & lastRow).ClearContents' char(10), ...
    '    ws2.Columns.AutoFit' char(10), ...
    '    ws3.Columns.AutoFit' char(10), ...
    '    ws4.Columns.AutoFit' char(10), ...
    '    ws5.Columns.AutoFit' char(10), ...
    '    ws6.Columns.AutoFit' char(10), ...
    '    ws7.Columns.AutoFit' char(10), ...
    '    ws8.Columns.AutoFit' char(10), ...
    '    ws9.Columns.AutoFit' char(10), ...
    '    ws10.Columns.AutoFit' char(10), ...
    '    wsMain.Name = fileName & "CL"' char(10), ...
    'End Sub'
    ];

%% Step 3: Main Processing Loop for Excel Files
% Loop over the Excel files of the folder.
for i = 1:length(excelFiles)
    % Get the current file name
    fileName = excelFiles(i).name;

%% Step 3.1: File Filtering
% Skip files whose name contains "Output" or "Capacity".
    if contains(fileName, 'Output') || contains(fileName, 'Capacity')
        disp(['Skipped file ', num2str(i), ' of ', num2str(length(excelFiles)), ...
            ' - File name contains "Output" or "Capacity"']);
        continue; % Skip to the next file
    end
    
    % Construct the full file path
    filePath = fullfile(folderPath, fileName);

%% Step 3.2: Excel Application Handling
    try
        % Create Excel COM server instance
        excelApp = actxserver('Excel.Application');
        
        % Open the workbook
        excelWorkbook = excelApp.Workbooks.Open(filePath);

%% Step 3.3: Workbook Validation
% Process only workbooks that have one sheet, named "Sheet1" (an export not yet segregated).
        if excelWorkbook.Sheets.Count > 1
            disp(['Skipped file ', num2str(i), ' of ', num2str(length(excelFiles)), ...
                ' - File contains more than one sheet']);
            excelWorkbook.Close; % Close the workbook
            excelApp.Quit; % Quit Excel application
            delete(excelApp); % Delete the Excel COM object
            continue; % Skip to the next file
        end
        
        % Verify the sheet name is "Sheet1"
        if ~strcmp(excelWorkbook.Sheets.Item(1).Name, 'Sheet1')
            disp(['Skipped file ', num2str(i), ' of ', num2str(length(excelFiles)), ...
                ' - Sheet name is not "Sheet1"']);
            excelWorkbook.Close;
            excelApp.Quit;
            delete(excelApp);
            continue;
        end

%% Step 3.4: VBA Macro Injection and Execution
% Add the two VBA modules to the workbook and run them.
        module1 = excelWorkbook.VBProject.VBComponents.Add(1);
        module1.CodeModule.AddFromString(vbaCode1);
        
        % Add VBA module 2 to the workbook
        module2 = excelWorkbook.VBProject.VBComponents.Add(1);
        module2.CodeModule.AddFromString(vbaCode2);
        
        % Execute the VBA macros
        excelApp.Run('EraseTextForAllWorksheets');
        excelApp.Run('SegregateDataAndRenameSheets');

%% Step 3.5: Save and Close
% Save the workbook, close it and quit Excel.
        excelWorkbook.Save;
        
        % Close the workbook
        excelWorkbook.Close(false);
        
        % Quit Excel application and clean up
        excelApp.Quit;
        delete(excelApp);
        
        % Display progress
        disp(['Processed file ', num2str(i), ' of ', num2str(length(excelFiles))]);
        
    end % End of try block
end % End of main loop

%% SECTION 2: DEMAND-CAPACITY RATIO (DCR) CALCULATION
% Computes the demand-to-capacity ratio (DCR) of every lining element from the absolute maximum bending moment and shear force of the time history and the axial force at the same time step, against the capacity curves, and counts the elements in each damage state. Units: bending moment (BM) in kN·m, shear force (SF) in kN.
clear all
clc

%% Step 1: Initialize and Get Excel Files
% The result files and "0) Capacity_Curves.xlsx" are read from the folder of this script.
currentFolder = fileparts(mfilename('fullpath'));

% List all Excel files in the current folder
excelFiles = dir(fullfile(currentFolder, '*.xlsx'));

%% Step 2: Main Processing Loop
% Loop over the Excel files of the folder.
for fileIdx = 1:numel(excelFiles)
    % Get the current file name
    file = excelFiles(fileIdx).name;

%% Step 2.1: File Filtering
% Skip the capacity curves file and the output files.
    if contains(file, '0) Capacity_Curves.xlsx') || contains(file, 'Output')
        disp(['Skipping file: ', file]);
        continue;
    end
    
    % Build the full file path
    fullFilePath = fullfile(currentFolder, file);
    
    % Display processing status
    disp(['Processing Excel file: ', file]);

%% Step 2.2: Sheet Processing
    try
        % Get all sheet names from the Excel file
        [~, sheetNames_results_file] = xlsfinfo(fullFilePath);
        
        % Process each sheet in the workbook
        for i = 1:length(sheetNames_results_file)
            disp(['Excel file successfully read: ', sheetNames_results_file{i}]);
            
            % Read the entire sheet data
            data_full = xlsread(fullFilePath, sheetNames_results_file{i});
            
            % Get dimensions of the data
            [rows,col] = size(data_full);

%% Step 2.3: Import Capacity Curves
% Read the capacity curves from the first sheet of "0) Capacity_Curves.xlsx".
            capacity_curves_file = "0) Capacity_Curves.xlsx";
            sheetNames_capacity_curves = sheetnames(capacity_curves_file);
            capacity_curves_respository = xlsread(capacity_curves_file, ...
                sheetNames_capacity_curves{1});

%% Step 2.4: Select Appropriate Capacity Curves
% Capacity curves by sheet, that is, by part of the lining: rows 1 to 3 hold the bending moment curves and rows 9 to 21 the shear force curves.
            if i == 1
                % Crown lining capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,1:2);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,1:2);
            elseif i == 2
                % Tapered wall 1 capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,3:4);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,3:4);
            elseif i == 3
                % Tapered wall 2 capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,5:6);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,3:4);
            elseif i == 4
                % Tapered wall 3 capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,7:8);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,3:4);
            elseif i == 5
                % Tapered wall 4 capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,9:10);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,3:4);
            elseif 5<i<9
                % Wall lining capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,11:12);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,3:4);
            else
                % Steel lining capacity curves
                capacity_BM_FOS_1 = capacity_curves_respository(1:3,13:14);
                capacity_SF_FOS_1 = capacity_curves_respository(9:21,7:8);
            end

%% Step 2.5: Data Cleaning - Remove Unnecessary Columns
% Keep columns 1 to 3 and every second column from column 4 (columns 5, 7, 9, ... are dropped); this removes the duplicate or empty columns of the GTS NX export.
            if col >=1
                columnstodelete = 4:2:col;  % Every other column from 4 onwards
                columnstodelete = [1,2,3,columnstodelete];  % Include first 3 columns
                data_real = data_full(:, columnstodelete);  % Create cleaned matrix
            end

%% Step 2.6: Extract Summary Rows
% The last three rows of the GTS NX export hold Min, Max and Abs Max.
            Min_values_results = data_real(rows-2, :);
            Max_values_results = data_real(rows-1, :);
            Abs_Max_results = data_real(rows, :);
            
            % Remove summary rows from main data
            data_real = data_real(1:rows-3,:);
            
            % Update dimensions after cleaning
            [rows,col] = size(data_real);

%% Step 2.7: Find Maximum Bending Moments
% Bending moment: every third column from column 6.
            TS_1 = 0;  % Counter for elements
            for inc_1 = 6:3:col
                % Store element number
                Abs_Max_BM(1,TS_1+1) = data_real(1,inc_1);
                
                % Find time step where absolute maximum occurs
                temp_timestep_of_BM = find(data_real(:,inc_1)==Abs_Max_results(1,inc_1));
                Abs_Max_BM(2,TS_1+1) = temp_timestep_of_BM(1);
                
                % Store absolute maximum bending moment value
                Abs_Max_BM(3,TS_1+1) = Abs_Max_results(1,inc_1);
                TS_1 = TS_1+1;
            end

%% Step 2.8: Get Axial Forces at Maximum Bending Moment
% Axial force (every third column from column 4) at the time step of the maximum bending moment.
            TS_2 = 0;
            for inc_2 = 4:3:col
                % Multiply by -1 to convert sign convention (tension/compression)
                Abs_Max_BM(4,TS_2+1) = data_real(Abs_Max_BM(2,TS_2+1),inc_2)*(-1);
                TS_2 = TS_2+1;
            end
            
            % Display number of elements analyzed
            No_of_elements_in_lining = TS_1;
            disp(['Number of elements in the lining = ', num2str(No_of_elements_in_lining)]);

%% Step 2.9: Find Maximum Shear Forces
% Shear force: every third column from column 5.
            TS_3 = 0;
            for inc_3 = 5:3:col
                % Store element number
                Abs_Max_SF(1,TS_3+1) = data_real(1,inc_3);
                
                % Find time step where absolute maximum occurs
                temp_timestep_of_SF = find(data_real(:,inc_3)==Abs_Max_results(1,inc_3));
                Abs_Max_SF(2,TS_3+1) = temp_timestep_of_SF(1);
                
                % Store absolute maximum shear force value
                Abs_Max_SF(3,TS_3+1) = Abs_Max_results(1,inc_3);
                TS_3 = TS_3+1;
            end

%% Step 2.10: Get Axial Forces at Maximum Shear Force
% Axial force at the time step of the maximum shear force.
            TS_4 = 0;
            for inc_4 = 4:3:col
                % Multiply by -1 to convert sign convention
                Abs_Max_SF(4,TS_4+1) = data_real(Abs_Max_SF(2,TS_4+1),inc_4)*(-1);
                TS_4 = TS_4+1;
            end

%% Step 2.11: Calculate Capacities and DCR
% Capacity interpolated at the axial force; DCR = |demand| / capacity.
            for inc_5 = 1:1:size(Abs_Max_BM,2)
                % Interpolate capacity based on axial force
                Abs_Max_BM(5,inc_5) = interp1(capacity_BM_FOS_1(:,2), ...
                    capacity_BM_FOS_1(:,1), ...
                    Abs_Max_BM(4,inc_5));
                % Calculate Demand-Capacity Ratio (DCR)
                Abs_Max_BM(6,inc_5) = abs(Abs_Max_BM(3,inc_5)/Abs_Max_BM(5,inc_5));
            end
            
            % Shear force capacity interpolation and DCR calculation
            for inc_6 = 1:1:size(Abs_Max_SF,2)
                % Interpolate capacity based on axial force
                Abs_Max_SF(5,inc_6) = interp1(capacity_SF_FOS_1(:,2), ...
                    capacity_SF_FOS_1(:,1), ...
                    Abs_Max_SF(4,inc_6));
                % Calculate Demand-Capacity Ratio (DCR)
                Abs_Max_SF(6,inc_6) = abs(Abs_Max_SF(3,inc_6)/Abs_Max_SF(5,inc_6));
            end

%% Step 2.12: Categorize Damage States
% DCR limits of the damage states: None < 1.0 ≤ Minor < 1.5 ≤ Moderate < 2.5 ≤ Extensive < 3.5 ≤ Collapse.
            None_BM= 0; Minor_BM = 0; Moderate_BM = 0;
            Extensive_BM = 0; Collapse_BM = 0;
            None_SF= 0; Minor_SF = 0; Moderate_SF = 0;
            Extensive_SF = 0; Collapse_SF = 0;
            
            % Categorize elements based on DCR thresholds
            for inc_7 = 1:1:size(Abs_Max_BM,2)
                % Bending moment damage states
                if Abs_Max_BM(6,inc_7)< 1.0
                    None_BM = None_BM+1;
                elseif Abs_Max_BM(6,inc_7) < 1.5
                    Minor_BM = Minor_BM+1;
                elseif Abs_Max_BM(6,inc_7) < 2.5
                    Moderate_BM = Moderate_BM+1;
                elseif Abs_Max_BM(6,inc_7) < 3.5
                    Extensive_BM = Extensive_BM+1;
                else
                    Collapse_BM = Collapse_BM +1;
                    % Record element number for collapsed elements
                    Element_of_Collapse_in_BM(Collapse_BM) = data_real(1,6+3*(inc_7-1));
                end
                
                % Shear force damage states
                if Abs_Max_SF(6,inc_7)< 1.0
                    None_SF = None_SF+1;
                elseif Abs_Max_SF(6,inc_7) < 1.5
                    Minor_SF = Minor_SF+1;
                elseif Abs_Max_SF(6,inc_7) < 2.5
                    Moderate_SF = Moderate_SF+1;
                elseif Abs_Max_SF(6,inc_7) < 3.5
                    Extensive_SF = Extensive_SF+1;
                else
                    Collapse_SF = Collapse_SF +1;
                    % Record element number for collapsed elements
                    Element_of_Collapse_in_SF(Collapse_SF) = data_real(1,5+3*(inc_7-1));
                end
            end

%% Step 2.13: Display Results Summary
% Print the number of elements in each damage state, for bending moment and shear force.
            disp(['The number of elements failed in bending moment at different damage states in ', ...
                sheetNames_results_file{i},' are as follows:'] );
            disp(['None = ', num2str(None_BM)]);
            disp(['Minor = ', num2str(Minor_BM)]);
            disp(['Moderate = ', num2str(Moderate_BM)]);
            disp(['Extensive = ', num2str(Extensive_BM)]);
            disp(['Collapse = ', num2str(Collapse_BM)]);
            
            % Display collapsed elements if any
            if Collapse_BM >0
                disp(['The elements that have experienced collapse in bending moment are:']);
                disp([num2str(Element_of_Collapse_in_BM(Element_of_Collapse_in_BM>0))]);
                disp('       ');
            end
            % Display shear force damage state summary
            disp(['The number of elements failed in shear force at different damage states in ', ...
                sheetNames_results_file{i},' are as follows:'] );
            disp(['None = ', num2str(None_SF)]);
            disp(['Minor = ', num2str(Minor_SF)]);
            disp(['Moderate = ', num2str(Moderate_SF)]);
            disp(['Extensive = ', num2str(Extensive_SF)]);
            disp(['Collapse = ', num2str(Collapse_SF)]);
            
            % Display collapsed elements if any
            if Collapse_SF > 0
                disp(['The elements that have experienced collapse in shear force are:']);
                disp(num2str(Element_of_Collapse_in_SF(Element_of_Collapse_in_SF>0)));
            end
            disp('----------------------------------------------------------------------------------------------------------------------- ');

%% Step 2.14: Prepare Results Tables
% Names of the parts of the lining, in the order of the sheets.
            tunnel_locations = {'Crown Lining','Tapered 1','Tapered 2', 'Tapered 3',...
                'Tapered 4','Wall Lining Heading', 'Wall Lining Benching', ...
                'Invert Lining','Steel Lining Heading', 'Steel Lining Benching'};
            
            % Create summary tables for bending moment results
            final_results_BM{i, :} = table(string(tunnel_locations{i}), ...
                None_BM, Minor_BM, Moderate_BM, ...
                Extensive_BM, Collapse_BM);
            
            % Create summary tables for shear force results
            final_results_SF{i, :} = table(string(tunnel_locations{i}), ...
                None_SF, Minor_SF, Moderate_SF, ...
                Extensive_SF, Collapse_SF);

%% Step 2.15: Generate Output File
% The output file is named after the result file, with the suffix "_Output".
            [~, baseFileName, ~] = fileparts(file);
            
            % Create output filename with '_Output' suffix
            filename = [baseFileName,'_Output','.xlsx'];

%% Step 2.16: Write DCR Results to Excel
% Write the DCR matrices to sheets DCR_BM and DCR_SF; append if the output file exists.
            if exist(filename, 'file') == 0
                % Create new file and write DCR matrices
                writematrix(Abs_Max_BM, filename, 'Sheet', 'DCR_BM');
                writematrix(Abs_Max_SF, filename, 'Sheet', 'DCR_SF');
            else
                % Append to existing file
                writematrix(Abs_Max_BM, filename, 'Sheet', 'DCR_BM', 'WriteMode', 'append');
                writematrix(Abs_Max_SF, filename, 'Sheet', 'DCR_SF', 'WriteMode', 'append');
            end

%% Step 2.17: Write Summary Tables
% Write the damage-state counts to sheet Final_results: bending moment from row 2i − 1, shear force from row 20 + 2i.
            writetable(final_results_BM{i, :}, filename, ...
                'Sheet', 'Final_results', ...
                'Range', ['A' num2str((2*i)-1)]);
            
            % Write shear force summary table
            % Row position: 20+(2*i) for SF results (offset by 20 rows)
            writetable(final_results_SF{i, :}, filename, ...
                'Sheet', 'Final_results', ...
                'Range', ['A' num2str(20+(2*i))]);

%% Step 2.18: Clear Variables for Next Iteration
            % Keep only essential variables for the next sheet
            clearvars -except file fullFilePath i data_full sheetNames_results_file ...
                currentFolder excelFiles fileIdx;
            
        end % End of sheet loop
        
    catch ME

%% Error Handling
% Print the error and continue with the next file.
        disp(['Error processing Excel file ', file, ': ', ME.message]);
        % Continue to the next file
        continue;
    end
    
end % End of file loop
