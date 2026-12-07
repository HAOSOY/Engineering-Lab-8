function Poling_AutoLog_Pro_Kasa()
% POLING_AUTOLOG_PRO
% Clean popup + main Excel log + per-run folders + raw CSV + fault logging
% Uses legacy gpib() for compatibility with older working MATLAB setups.

clc;

%% =========================
% USER SETTINGS
% ==========================
% Save everything inside a folder in your current MATLAB folder

%% =========================
% DATA SAVE LOCATION
% ==========================
rootOutputFolder = 'C:\Users\IFM_M\OneDrive\Documents\poling_matlab_package\Poling_Data';

mainLogFolder = fullfile(rootOutputFolder, 'Main_Log');
runDataRoot   = fullfile(rootOutputFolder, 'Run_Data');
excelLogFile  = fullfile(mainLogFolder, 'Poling_Log.xlsx');

%% =========================
% EMAIL SETTINGS
% ==========================
emailEnabled = true;   % true = send email after run, false = do not send
defaultEmailTo = 'IFMAFPoling@outlook.com';

% Sender email account used by MATLAB sendmail
emailFrom = 'IFMAFPoling@outlook.com';
emailPassword = 'wcqeyohewbnaqxaz';

% SMTP settings
smtpServer = 'smtp-mail.outlook.com';
smtpPort = 587;

gpibVendor = 'ni';
gpibBoardIndex = 0;
gpibPrimaryAddress = 14;

%% =========================
% KASA HOT PLATE SETTINGS - ADDED
% ==========================
kasaEnabled = true;
kasaExe = 'C:\Users\IFM_M\AppData\Local\Python\pythoncore-3.14-64\Scripts\kasa.exe';
kasaHost = '192.168.0.91';
kasaUser = 'hamilton@internationalfabricmachines.com';
kasaPassword = '123234fibers';
kasaOutlet = 'Hot Plate P Station 2';

defaultDelayMin = 1;          % example oil warm-up time, change as needed

defaultHoldHigh_s = 4*60;    % 4 minutes
defaultHoldZero_s = 3*60;    % 3 minutes
defaultSweepTimePerStep_s = 1;
defaultSaveStep_s = 10;
defaultVoltageHoldStep_V = 100;
defaultVoltageSweepStep_V = 50;

defaultCurrentLimit_A = 5000e-6;
defaultCurrentTrip_A  = 5000e-6;

% Hidden advanced defaults
defaultAutoRetry = true;
defaultRetryDropPercent = 80;
defaultMaxRetryCount = 1;
defaultShortVoltageThreshold_V = 300;
defaultShortCurrentThreshold_uA = 80;

ensureFolder(rootOutputFolder);
ensureFolder(mainLogFolder);
ensureFolder(runDataRoot);

%% =========================
% INPUT BOX - SHORT VERSION
% ==========================
prompt = { ...
    'Draw number:', ...
    'Fiber number:', ...
    'Fiber length (cm):', ...
    'Capacitance BEFORE poling (nF) — use NaN if unknown:', ...
    'Maximum voltage (V):', ...
    'Hold time at max voltage (s):', ...
    'Hold time at 0 V (s):', ...
    'Voltage hold step (V):', ...
    'Voltage sweep step (V):', ...
    'Sweep time per step (s):', ...
    'Save interval during hold (s):', ...
    'Current limit (A):', ...
    'Current trip (A):', ...
    'Delay before start (min):', ...
    'Send results to email:'};

dlgtitle = 'Poling Run Setup';
dims = [1 55];

definput = { ...
    '17', ...
    '24', ...
    '9.6', ...
    'NaN', ...
    '10000', ...
    num2str(defaultHoldHigh_s), ...
    num2str(defaultHoldZero_s), ...
    num2str(defaultVoltageHoldStep_V), ...
    num2str(defaultVoltageSweepStep_V), ...
    num2str(defaultSweepTimePerStep_s), ...
    num2str(defaultSaveStep_s), ...
    num2str(defaultCurrentLimit_A), ...
    num2str(defaultCurrentTrip_A), ...
    num2str(defaultDelayMin), ...
    defaultEmailTo};

answer = inputdlg(prompt, dlgtitle, dims, definput);

if isempty(answer)
    disp('User cancelled the run.');
    return;
end

%% =========================
% PARSE INPUTS
% ==========================
param = struct();

param.drawNo = strtrim(answer{1});
param.fiberNo = strtrim(answer{2});
param.fiberLength_cm = str2double(answer{3});
param.fiberCapacitanceBefore_nF = str2double(answer{4});
param.maximumVoltage_V = str2double(answer{5});
param.timeForHold_s = [str2double(answer{6}); str2double(answer{7})];
param.voltageHoldStep_V = str2double(answer{8});
param.voltageSweepStep_V = str2double(answer{9});
param.timeStepSweep_s = str2double(answer{10});
param.timeStepResolution_s = str2double(answer{11});
param.currentLimit_A = str2double(answer{12});
param.currentTrip_A = str2double(answer{13});
param.delayBeforeStart_min = str2double(answer{14});
param.emailTo = strtrim(answer{15});

% After-poling capacitance not measured yet at run start
param.fiberCapacitanceAfter_nF = NaN;

% Email settings
param.emailEnabled = emailEnabled;
param.emailFrom = emailFrom;
param.emailPassword = emailPassword;
param.smtpServer = smtpServer;
param.smtpPort = smtpPort;

% Kasa settings - added
param.kasaEnabled = kasaEnabled;
param.kasaExe = kasaExe;
param.kasaHost = kasaHost;
param.kasaUser = kasaUser;
param.kasaPassword = kasaPassword;
param.kasaOutlet = kasaOutlet;

% Hidden advanced settings
param.autoRetryEnabled = defaultAutoRetry;
param.retryDropPercent = defaultRetryDropPercent;
param.maxRetryCount = defaultMaxRetryCount;
param.shortVoltageThreshold_V = defaultShortVoltageThreshold_V;
param.shortCurrentThreshold_uA = defaultShortCurrentThreshold_uA;

validateInputs(param);

%% =========================
% KASA ON - ADDED
% Turn the hot plate ON first, then use the existing delay as oil warm-up time.
% ==========================
kasaCleanupObj = onCleanup(@() safeKasaOff(param)); %#ok<NASGU>
if param.kasaEnabled
    [kasaStatus, kasaOutput] = setKasaOutlet(param, 'on');
    if kasaStatus ~= 0
        error('Kasa outlet ON command failed: %s', kasaOutput);
    end
end

%% =========================
% OPTIONAL DELAY AFTER INPUT
% ==========================
if param.delayBeforeStart_min > 0
    msgbox(sprintf('Poling will start in %.1f minutes.', param.delayBeforeStart_min), 'Delay Set');
    pause(param.delayBeforeStart_min * 60);
end

%% =========================
% RUN ID + FOLDERS
% ==========================
runStamp = datestr(now, 'yyyy-mm-dd_HHMMSS');
param.RunID = sprintf('Draw%s_Fiber%s_%s', sanitizeText(param.drawNo), sanitizeText(param.fiberNo), runStamp);

drawFolder  = fullfile(runDataRoot, ['Draw' sanitizeText(param.drawNo)]);
fiberFolder = fullfile(drawFolder, ['Fiber' sanitizeText(param.fiberNo)]);
runFolder   = fullfile(fiberFolder, param.RunID);

ensureFolder(drawFolder);
ensureFolder(fiberFolder);
ensureFolder(runFolder);

param.runFolder   = runFolder;
param.logTxtFile  = fullfile(runFolder, [param.RunID '.txt']);
param.matFile     = fullfile(runFolder, [param.RunID '.mat']);
param.figFile     = fullfile(runFolder, [param.RunID '.fig']);
param.pngFile     = fullfile(runFolder, [param.RunID '.png']);
param.rawCsvFile  = fullfile(runFolder, [param.RunID '_RawData.csv']);
param.excelLogFile = excelLogFile;

param.logFileID = fopen(param.logTxtFile, 'w');
if param.logFileID == -1
    error('Could not open log file: %s', param.logTxtFile);
end

fprintf(param.logFileID, 'RunID: %s\r\n', param.RunID);
fprintf(param.logFileID, 'Run started: %s\r\n', datestr(now));
fprintf(param.logFileID, 'Draw No: %s\r\n', param.drawNo);
fprintf(param.logFileID, 'Fiber No: %s\r\n', param.fiberNo);
fprintf(param.logFileID, 'Fiber Length (cm): %.6f\r\n', param.fiberLength_cm);
fprintf(param.logFileID, 'Capacitance BEFORE (nF): %.6f\r\n', param.fiberCapacitanceBefore_nF);
fprintf(param.logFileID, 'Capacitance AFTER (nF): %.6f\r\n', param.fiberCapacitanceAfter_nF);
fprintf(param.logFileID, 'Maximum Voltage (V): %.6f\r\n', param.maximumVoltage_V);
fprintf(param.logFileID, 'Hold High (s): %.6f\r\n', param.timeForHold_s(1));
fprintf(param.logFileID, 'Hold Zero (s): %.6f\r\n', param.timeForHold_s(2));
fprintf(param.logFileID, 'Voltage Hold Step (V): %.6f\r\n', param.voltageHoldStep_V);
fprintf(param.logFileID, 'Voltage Sweep Step (V): %.6f\r\n', param.voltageSweepStep_V);
fprintf(param.logFileID, 'Sweep Time Step (s): %.6f\r\n', param.timeStepSweep_s);
fprintf(param.logFileID, 'Save Interval (s): %.6f\r\n', param.timeStepResolution_s);
fprintf(param.logFileID, 'Current Limit (A): %.6g\r\n', param.currentLimit_A);
fprintf(param.logFileID, 'Current Trip (A): %.6g\r\n', param.currentTrip_A);
fprintf(param.logFileID, 'Delay Before Start (min): %.6f\r\n', param.delayBeforeStart_min);
fprintf(param.logFileID, 'Email Enabled: %d\r\n', param.emailEnabled);
fprintf(param.logFileID, 'Send Results To: %s\r\n', param.emailTo);
fprintf(param.logFileID, 'Auto Retry Enabled: %d\r\n', param.autoRetryEnabled);
fprintf(param.logFileID, 'Retry Drop Percent: %.6f\r\n', param.retryDropPercent);
fprintf(param.logFileID, 'Max Retry Count: %.6f\r\n', param.maxRetryCount);
fprintf(param.logFileID, 'Short Check Voltage Threshold (V): %.6f\r\n', param.shortVoltageThreshold_V);
fprintf(param.logFileID, 'Short Check Current Threshold (uA): %.6f\r\n', param.shortCurrentThreshold_uA);

%% =========================
% RUNTIME VARIABLES
% ==========================
VoltageSupply = [];
statusText = "Unknown";
faultReason = "";
faultVoltage_V = NaN;
faultCurrent_A = NaN;
possibleShortFlag = false;

result = nan(3, 400000); % [time; voltage; current]
idx = 1;

runStartDT = datetime('now');
runStartTic = tic;

cleanupObj = onCleanup(@() safeCleanup(VoltageSupply, param)); %#ok<NASGU>

%% =========================
% CONNECT TO INSTRUMENT
% ==========================
try
    delete(instrfind); %#ok<INSTFIN>
catch
end

try
    VoltageSupply = gpib(gpibVendor, gpibBoardIndex, gpibPrimaryAddress);
    fopen(VoltageSupply);
    idn = strtrim(query(VoltageSupply, '*IDN?'));
    fprintf(param.logFileID, 'Instrument ID: %s\r\n', idn);
catch ME
    fprintf(param.logFileID, 'ERROR opening instrument: %s\r\n', ME.message);
    fclose(param.logFileID);
    error('Could not connect to instrument. Check GPIB address / cable / NI setup.\n%s', ME.message);
end

%% =========================
% MAIN RUN WITH OPTIONAL RETRY
% ==========================
attempt = 0;
maxAttempts = 1 + double(param.autoRetryEnabled) * double(param.maxRetryCount);
requestedMaxVoltage_V = param.maximumVoltage_V;

while attempt < maxAttempts
    attempt = attempt + 1;

if attempt == 1
    runMaxVoltage_V = requestedMaxVoltage_V;
else
    if ~isnan(faultVoltage_V)
        runMaxVoltage_V = faultVoltage_V * (1 - param.retryDropPercent/100);
    else
        runMaxVoltage_V = requestedMaxVoltage_V * (1 - param.retryDropPercent/100);
    end
    runMaxVoltage_V = max(param.voltageHoldStep_V, round(runMaxVoltage_V));
end

    fprintf(param.logFileID, 'Attempt %d of %d | MaxVoltageThisAttempt_V = %.6f\r\n', attempt, maxAttempts, runMaxVoltage_V);

    try
        VoltageSupplyCommand(VoltageSupply, 'VSET 0', param);
        pause(0.2);
        VoltageSupplyCommand(VoltageSupply, 'HVON', param);
        VoltageSupplyCommand(VoltageSupply, sprintf('ILIM %.6g', param.currentLimit_A), param);
        VoltageSupplyCommand(VoltageSupply, sprintf('ITRP %.6g', param.currentTrip_A), param);

        result(:, idx) = getResult(runStartTic, VoltageSupply);
        idx = idx + 1;

        for V_hold = param.voltageHoldStep_V:param.voltageHoldStep_V:runMaxVoltage_V

            sweepValues = 0:param.voltageSweepStep_V:(V_hold - param.voltageSweepStep_V);

            wbSweep = waitbar(0, sprintf('Sweeping to %.0f V', V_hold));
            try
                for i = 1:numel(sweepValues)
                    Vsweep = sweepValues(i);
                    VoltageSupplyCommand(VoltageSupply, sprintf('VSET %.0f', Vsweep), param);
                    pause(param.timeStepSweep_s);

                    result(:, idx) = getResult(runStartTic, VoltageSupply);
                    idx = idx + 1;

                    if numel(sweepValues) > 0
                        waitbar(i / numel(sweepValues), wbSweep);
                    end

                    [hasFault, thisFaultVoltage, thisFaultCurrent, thisFaultReason] = checkCurrentFault(VoltageSupply, param, result(:,1:idx-1), "Current fault during sweep");
                    if hasFault
                        faultVoltage_V = thisFaultVoltage;
                        faultCurrent_A = thisFaultCurrent;
                        faultReason = thisFaultReason;

                        if faultVoltage_V <= param.shortVoltageThreshold_V && abs(faultCurrent_A)*1e6 >= param.shortCurrentThreshold_uA
                            possibleShortFlag = true;
                        end

                        error(char(thisFaultReason));
                    end
                end
            catch ME
                if isgraphics(wbSweep), close(wbSweep); end
                rethrow(ME);
            end
            if isgraphics(wbSweep), close(wbSweep); end

            VoltageSupplyCommand(VoltageSupply, sprintf('VSET %.0f', V_hold), param);
            nStepsHigh = max(1, ceil(param.timeForHold_s(1) / param.timeStepResolution_s));

            wbHigh = waitbar(0, sprintf('Holding at %.0f V', V_hold));
            try
                for k = 1:nStepsHigh
                    pause(param.timeStepResolution_s);

                    result(:, idx) = getResult(runStartTic, VoltageSupply);
                    idx = idx + 1;
                    waitbar(k / nStepsHigh, wbHigh);

                    [hasFault, thisFaultVoltage, thisFaultCurrent, thisFaultReason] = checkCurrentFault(VoltageSupply, param, result(:,1:idx-1), "Current fault during high hold");
                    if hasFault
                        faultVoltage_V = thisFaultVoltage;
                        faultCurrent_A = thisFaultCurrent;
                        faultReason = thisFaultReason;

                        if faultVoltage_V <= param.shortVoltageThreshold_V && abs(faultCurrent_A)*1e6 >= param.shortCurrentThreshold_uA
                            possibleShortFlag = true;
                        end

                        error(char(thisFaultReason));
                    end
                end
            catch ME
                if isgraphics(wbHigh), close(wbHigh); end
                rethrow(ME);
            end
            if isgraphics(wbHigh), close(wbHigh); end

            VoltageSupplyCommand(VoltageSupply, 'VSET 0', param);
            nStepsZero = max(1, ceil(param.timeForHold_s(2) / param.timeStepResolution_s));

            wbZero = waitbar(0, 'Holding at 0 V');
            try
                for k = 1:nStepsZero
                    pause(param.timeStepResolution_s);

                    result(:, idx) = getResult(runStartTic, VoltageSupply);
                    idx = idx + 1;
                    waitbar(k / nStepsZero, wbZero);

                    [hasFault, thisFaultVoltage, thisFaultCurrent, thisFaultReason] = checkCurrentFault(VoltageSupply, param, result(:,1:idx-1), "Current fault during zero hold");
                    if hasFault
                        faultVoltage_V = thisFaultVoltage;
                        faultCurrent_A = thisFaultCurrent;
                        faultReason = thisFaultReason;

                        if faultVoltage_V <= param.shortVoltageThreshold_V && abs(faultCurrent_A)*1e6 >= param.shortCurrentThreshold_uA
                            possibleShortFlag = true;
                        end

                        error(char(thisFaultReason));
                    end
                end
            catch ME
                if isgraphics(wbZero), close(wbZero); end
                rethrow(ME);
            end
            if isgraphics(wbZero), close(wbZero); end
        end

        VoltageSupplyCommand(VoltageSupply, 'VSET 0', param);
        pause(0.2);
        VoltageSupplyCommand(VoltageSupply, 'HVOF', param);

        statusText = "Success";
        faultReason = "";
        break

    catch ME
        statusText = "Error";
        if strlength(faultReason) == 0
            faultReason = string(ME.message);
        end

        fprintf(param.logFileID, 'Attempt %d failed: %s\r\n', attempt, ME.message);

        try
            VoltageSupplyCommand(VoltageSupply, 'VSET 0', param);
            pause(0.2);
            VoltageSupplyCommand(VoltageSupply, 'HVOF', param);
        catch
        end

        if ~(param.autoRetryEnabled && attempt < maxAttempts)
            break
        end
    end
end

%% =========================
% KASA OFF - ADDED
% Poling is finished (or all retry attempts ended), so turn the hot plate OFF.
% ==========================
if param.kasaEnabled
    [kasaStatus, kasaOutput] = setKasaOutlet(param, 'off');
    if kasaStatus ~= 0
        fprintf(param.logFileID, 'Kasa outlet OFF command failed: %s\r\n', kasaOutput);
    else
        fprintf(param.logFileID, 'Kasa outlet OFF: %s\r\n', param.kasaOutlet);
    end
end

%% =========================
% FINALIZE
% ==========================
runEndDT = datetime('now');

result = result(:, 1:idx-1);
result = result(:, all(~isnan(result), 1));

if isempty(result)
    totalRunTime_s = seconds(runEndDT - runStartDT);
    finalVoltage_V = NaN;
    finalCurrent_A = NaN;
    maxVoltageRecorded_V = NaN;
    maxCurrentRecorded_A = NaN;
else
    totalRunTime_s = result(1,end);
    finalVoltage_V = result(2,end);
    finalCurrent_A = result(3,end);
    maxVoltageRecorded_V = max(result(2,:));
    maxCurrentRecorded_A = max(abs(result(3,:)));
end

fprintf(param.logFileID, 'Run ended: %s\r\n', datestr(now));
fprintf(param.logFileID, 'Status: %s\r\n', statusText);
fprintf(param.logFileID, 'FaultReason: %s\r\n', char(faultReason));
fprintf(param.logFileID, 'FaultVoltage_V: %.6f\r\n', faultVoltage_V);
fprintf(param.logFileID, 'FaultCurrent_A: %.12f\r\n', faultCurrent_A);
fprintf(param.logFileID, 'FaultCurrent_uA: %.6f\r\n', faultCurrent_A * 1e6);
fprintf(param.logFileID, 'PossibleShortFlag: %d\r\n', possibleShortFlag);
fprintf(param.logFileID, 'MaxVoltageRecorded_V: %.6f\r\n', maxVoltageRecorded_V);
fprintf(param.logFileID, 'MaxCurrentRecorded_A: %.12f\r\n', maxCurrentRecorded_A);
fprintf(param.logFileID, 'MaxCurrentRecorded_uA: %.6f\r\n', maxCurrentRecorded_A * 1e6);

save(param.matFile, 'param', 'result', 'statusText', 'faultReason', 'faultVoltage_V', 'faultCurrent_A', 'possibleShortFlag');

try
    plotFigImproved(result, param, statusText, faultReason);
catch MEplot
    fprintf(param.logFileID, 'Plot error: %s\r\n', MEplot.message);
end

try
    writeRawCsv(param, result, statusText);
catch MEcsv
    fprintf(param.logFileID, 'Raw CSV write error: %s\r\n', MEcsv.message);
end

try
    appendToExcelLog(excelLogFile, param, result, statusText, runStartDT, runEndDT, ...
        totalRunTime_s, finalVoltage_V, finalCurrent_A, maxVoltageRecorded_V, ...
        maxCurrentRecorded_A, faultReason, faultVoltage_V, faultCurrent_A, possibleShortFlag);
catch MEexcel
    fprintf(param.logFileID, 'Excel logging error: %s\r\n', MEexcel.message);
end

try
    sendRunEmail(param, statusText, faultReason, faultVoltage_V, faultCurrent_A, ...
        totalRunTime_s, maxVoltageRecorded_V, maxCurrentRecorded_A);
catch MEemail
    fprintf(param.logFileID, 'Email send error: %s\r\n', MEemail.message);
end

try
    fclose(param.logFileID);
catch
end

msgbox(sprintf('Poling run finished.\nStatus: %s', statusText));
beep;

end

%% =========================================================
% VALIDATION
% ==========================================================
function validateInputs(param)

if isempty(param.drawNo)
    error('Draw number cannot be empty.');
end
if isempty(param.fiberNo)
    error('Fiber number cannot be empty.');
end

checkFinitePositive(param.fiberLength_cm, 'Fiber length');
checkFinitePositive(param.maximumVoltage_V, 'Maximum voltage');
checkFinitePositive(param.timeForHold_s(1), 'Hold time at max voltage');
checkFinitePositive(param.timeForHold_s(2), 'Hold time at 0 V');
checkFinitePositive(param.voltageHoldStep_V, 'Voltage hold step');
checkFinitePositive(param.voltageSweepStep_V, 'Voltage sweep step');
checkFinitePositive(param.timeStepSweep_s, 'Sweep time per step');
checkFinitePositive(param.timeStepResolution_s, 'Save interval');
checkFinitePositive(param.currentLimit_A, 'Current limit');
checkFinitePositive(param.currentTrip_A, 'Current trip');

if ~(isfinite(param.fiberCapacitanceBefore_nF) || isnan(param.fiberCapacitanceBefore_nF))
    error('Capacitance BEFORE must be a number or NaN.');
end

if ~(isfinite(param.fiberCapacitanceAfter_nF) || isnan(param.fiberCapacitanceAfter_nF))
    error('Capacitance AFTER must be a number or NaN.');
end

if ~(isnumeric(param.delayBeforeStart_min) && isscalar(param.delayBeforeStart_min) && isfinite(param.delayBeforeStart_min) && param.delayBeforeStart_min >= 0)
    error('Delay before start must be 0 or a positive number.');
end

if param.emailEnabled && isempty(strtrim(param.emailTo))
    error('Email address cannot be empty when email sending is enabled.');
end

if param.maximumVoltage_V < param.voltageHoldStep_V
    error('Maximum voltage must be >= voltage hold step.');
end

checkFinitePositiveOrZero(param.retryDropPercent, 'Retry voltage drop percent');
checkFinitePositiveOrZero(param.maxRetryCount, 'Maximum retry count');
checkFinitePositiveOrZero(param.shortVoltageThreshold_V, 'Possible short voltage threshold');
checkFinitePositiveOrZero(param.shortCurrentThreshold_uA, 'Possible short current threshold');

end

function checkFinitePositive(x, nameText)
if ~(isnumeric(x) && isscalar(x) && isfinite(x) && x > 0)
    error('%s must be a positive number.', nameText);
end
end

function checkFinitePositiveOrZero(x, nameText)
if ~(isnumeric(x) && isscalar(x) && isfinite(x) && x >= 0)
    error('%s must be 0 or a positive number.', nameText);
end
end

%% =========================================================
% INSTRUMENT / FAULT HELPERS
% ==========================================================
function VoltageSupplyCommand(VoltageSupply, strCmd, param)
fprintf(VoltageSupply, strCmd);
fprintf(param.logFileID, '%s | %s\r\n', datestr(now, 'yyyy-mm-dd HH:MM:SS'), strCmd);
end

function tVI = getResult(tstart, VoltageSupply)
result_t = toc(tstart);
result_V = str2double(strtrim(query(VoltageSupply, 'VOUT?')));
result_I = str2double(strtrim(query(VoltageSupply, 'IOUT?')));
tVI = [result_t; result_V; result_I];
end

function [hasFault, faultVoltage_V, faultCurrent_A, faultReason] = checkCurrentFault(VoltageSupply, param, partialResult, faultMessage)
hasFault = false;
faultVoltage_V = NaN;
faultCurrent_A = NaN;
faultReason = "";

try
    STB3 = str2double(strtrim(query(VoltageSupply, '*STB? 3')));
catch
    STB3 = 0;
end

try
    STB2 = str2double(strtrim(query(VoltageSupply, '*STB? 2')));
catch
    STB2 = 0;
end

status = STB3 + STB2;

if status > 0
    hasFault = true;

    if ~isempty(partialResult)
        faultVoltage_V = partialResult(2,end);
        faultCurrent_A = partialResult(3,end);
    end

    faultReason = string(faultMessage);

    fprintf(param.logFileID, 'FAULT: %s\r\n', char(faultReason));
    fprintf(param.logFileID, 'FAULT Voltage (V): %.6f\r\n', faultVoltage_V);
    fprintf(param.logFileID, 'FAULT Current (A): %.12f\r\n', faultCurrent_A);
    fprintf(param.logFileID, 'FAULT Current (uA): %.6f\r\n', faultCurrent_A * 1e6);

    save(param.matFile, 'param', 'partialResult', 'faultVoltage_V', 'faultCurrent_A', 'faultReason');
end
end

%% =========================================================
% OUTPUT HELPERS
% ==========================================================
function plotFigImproved(result, param, statusText, faultReason)

if isempty(result)
    warning('No data to plot.');
    return;
end

t_s = result(1,:);
V_V = result(2,:);
I_A = result(3,:);

[t_plot, t_label] = chooseTimeAxis(t_s);
[I_plot, I_label] = chooseCurrentAxis(I_A);

f = figure('Color', 'w', 'Name', sprintf('Fiber %s Draw %s', param.fiberNo, param.drawNo), ...
    'Position', [100 100 1300 550]);

tiledlayout(1,2, 'Padding', 'compact', 'TileSpacing', 'compact');

nexttile;
plot(t_plot, V_V, 'LineWidth', 2.0);
grid on; box on;
xlabel(t_label, 'FontWeight', 'bold');
ylabel('Voltage (V)', 'FontWeight', 'bold');
title(sprintf('Voltage vs Time | Fiber %s | %s', param.fiberNo, statusText), 'FontWeight', 'bold');
set(gca, 'FontSize', 11);
xlim(autoPadAxis(t_plot));
ylim(autoPadAxis(V_V));

nexttile;
plot(t_plot, I_plot, 'LineWidth', 2.0);
grid on; box on;
xlabel(t_label, 'FontWeight', 'bold');
ylabel(I_label, 'FontWeight', 'bold');
title(sprintf('Current vs Time | Fiber %s | %s', param.fiberNo, statusText), 'FontWeight', 'bold');
set(gca, 'FontSize', 11);
xlim(autoPadAxis(t_plot));
ylim(autoPadAxis(I_plot));

capBeforeText = 'unknown';
if ~isnan(param.fiberCapacitanceBefore_nF)
    capBeforeText = sprintf('%.4f nF', param.fiberCapacitanceBefore_nF);
end

capAfterText = 'unknown';
if ~isnan(param.fiberCapacitanceAfter_nF)
    capAfterText = sprintf('%.4f nF', param.fiberCapacitanceAfter_nF);
end

if strlength(faultReason) == 0
    topText = sprintf('Poling Run | %s | Max %.2f kV | Cap Before %s | Cap After %s', ...
        param.RunID, param.maximumVoltage_V/1000, capBeforeText, capAfterText);
else
    topText = sprintf('Poling Run | %s | Max %.2f kV | Cap Before %s | Cap After %s | Fault: %s', ...
        param.RunID, param.maximumVoltage_V/1000, capBeforeText, capAfterText, char(faultReason));
end

sgtitle(topText, 'FontWeight', 'bold');

savefig(f, param.figFile);
exportgraphics(f, param.pngFile, 'Resolution', 220);
end

function [t_plot, labelText] = chooseTimeAxis(t_s)
tmax = max(t_s);
if tmax >= 3600
    t_plot = t_s / 3600;
    labelText = 'Time (hours)';
elseif tmax >= 60
    t_plot = t_s / 60;
    labelText = 'Time (min)';
else
    t_plot = t_s;
    labelText = 'Time (s)';
end
end

function [I_plot, labelText] = chooseCurrentAxis(I_A)
maxAbsI = max(abs(I_A));
if maxAbsI < 1e-9
    I_plot = I_A * 1e12; labelText = 'Current (pA)';
elseif maxAbsI < 1e-6
    I_plot = I_A * 1e9; labelText = 'Current (nA)';
elseif maxAbsI < 1e-3
    I_plot = I_A * 1e6; labelText = 'Current (\muA)';
elseif maxAbsI < 1
    I_plot = I_A * 1e3; labelText = 'Current (mA)';
else
    I_plot = I_A; labelText = 'Current (A)';
end
end

function lims = autoPadAxis(x)
x = x(:);
x = x(isfinite(x));
if isempty(x)
    lims = [0 1];
    return;
end
xmin = min(x);
xmax = max(x);
if xmin == xmax
    pad = max(abs(xmin)*0.1, 1);
    lims = [xmin-pad, xmax+pad];
else
    pad = 0.05*(xmax-xmin);
    lims = [xmin-pad, xmax+pad];
end
end

function writeRawCsv(param, result, statusText)
if isempty(result)
    T = table;
else
    n = size(result,2);
    T = table( ...
        repmat(string(param.RunID), n, 1), ...
        repmat(string(param.drawNo), n, 1), ...
        repmat(string(param.fiberNo), n, 1), ...
        repmat(param.fiberLength_cm, n, 1), ...
        repmat(param.fiberCapacitanceBefore_nF, n, 1), ...
        repmat(param.fiberCapacitanceAfter_nF, n, 1), ...
        result(1,:).', ...
        result(2,:).', ...
        result(3,:).', ...
        result(3,:).' * 1e6, ...
        repmat(string(statusText), n, 1), ...
        'VariableNames', {'RunID','DrawNo','FiberNo','FiberLength_cm','CapacitanceBefore_nF','CapacitanceAfter_nF','Time_s','Voltage_V','Current_A','Current_uA','Status'});
end
writetable(T, param.rawCsvFile);
end

function appendToExcelLog(excelFile, param, result, statusText, runStartDT, runEndDT, totalRunTime_s, ...
    finalVoltage_V, finalCurrent_A, maxVoltageRecorded_V, maxCurrentRecorded_A, ...
    faultReason, faultVoltage_V, faultCurrent_A, possibleShortFlag)

summaryRow = table( ...
    string(param.RunID), ...
    string(datestr(runStartDT, 'yyyy-mm-dd HH:MM:SS')), ...
    string(datestr(runEndDT,   'yyyy-mm-dd HH:MM:SS')), ...
    string(param.drawNo), ...
    string(param.fiberNo), ...
    param.fiberLength_cm, ...
    param.fiberCapacitanceBefore_nF, ...
    param.fiberCapacitanceAfter_nF, ...
    param.maximumVoltage_V, ...
    param.maximumVoltage_V / 1000, ...
    param.timeForHold_s(1), ...
    param.timeForHold_s(2), ...
    param.timeStepSweep_s, ...
    param.timeStepResolution_s, ...
    param.voltageHoldStep_V, ...
    param.voltageSweepStep_V, ...
    param.currentLimit_A, ...
    param.currentTrip_A, ...
    param.delayBeforeStart_min, ...
    param.autoRetryEnabled, ...
    param.retryDropPercent, ...
    param.maxRetryCount, ...
    param.shortVoltageThreshold_V, ...
    param.shortCurrentThreshold_uA, ...
    totalRunTime_s, ...
    finalVoltage_V, ...
    finalCurrent_A, ...
    finalCurrent_A * 1e6, ...
    maxVoltageRecorded_V, ...
    maxCurrentRecorded_A, ...
    maxCurrentRecorded_A * 1e6, ...
    string(statusText), ...
    string(faultReason), ...
    faultVoltage_V, ...
    faultCurrent_A, ...
    faultCurrent_A * 1e6, ...
    logical(possibleShortFlag), ...
    string(param.matFile), ...
    string(param.figFile), ...
    string(param.pngFile), ...
    string(param.logTxtFile), ...
    string(param.rawCsvFile), ...
    'VariableNames', { ...
    'RunID','RunStart','RunEnd','DrawNo','FiberNo', ...
    'FiberLength_cm','CapacitanceBefore_nF','CapacitanceAfter_nF', ...
    'MaximumVoltage_V','MaximumVoltage_kV', ...
    'HoldTimeHigh_s','HoldTimeZero_s', ...
    'SweepTimePerStep_s','SaveInterval_s', ...
    'VoltageHoldStep_V','VoltageSweepStep_V', ...
    'CurrentLimit_A','CurrentTrip_A','DelayBeforeStart_min', ...
    'AutoRetryEnabled','RetryDropPercent','MaxRetryCount', ...
    'ShortCheckVoltageThreshold_V','ShortCheckCurrentThreshold_uA', ...
    'TotalRunTime_s','FinalVoltage_V','FinalCurrent_A','FinalCurrent_uA', ...
    'MaxVoltageRecorded_V','MaxCurrentRecorded_A','MaxCurrentRecorded_uA', ...
    'Status','FaultReason','FaultVoltage_V','FaultCurrent_A','FaultCurrent_uA', ...
    'PossibleShortFlag','MatFile','FigFile','PngFile','LogTxtFile','RawCsvFile'} ...
    );

summarySheet = 'Summary';
rawSheet = 'RawData';

if isfile(excelFile)
    try
        oldSummary = readtable(excelFile, 'Sheet', summarySheet);
        summaryOut = [oldSummary; summaryRow];
    catch
        summaryOut = summaryRow;
    end
else
    summaryOut = summaryRow;
end

writetable(summaryOut, excelFile, 'Sheet', summarySheet);

if ~isempty(result)
    n = size(result,2);
    rawRows = table( ...
        repmat(string(param.RunID), n, 1), ...
        repmat(string(datestr(runStartDT, 'yyyy-mm-dd HH:MM:SS')), n, 1), ...
        repmat(string(param.drawNo), n, 1), ...
        repmat(string(param.fiberNo), n, 1), ...
        repmat(param.fiberLength_cm, n, 1), ...
        repmat(param.fiberCapacitanceBefore_nF, n, 1), ...
        repmat(param.fiberCapacitanceAfter_nF, n, 1), ...
        result(1,:).', ...
        result(2,:).', ...
        result(3,:).', ...
        result(3,:).' * 1e6, ...
        repmat(string(statusText), n, 1), ...
        'VariableNames', {'RunID','RunStart','DrawNo','FiberNo','FiberLength_cm','CapacitanceBefore_nF','CapacitanceAfter_nF','Time_s','Voltage_V','Current_A','Current_uA','Status'} ...
        );

    if isfile(excelFile)
        try
            oldRaw = readtable(excelFile, 'Sheet', rawSheet);
            rawOut = [oldRaw; rawRows];
        catch
            rawOut = rawRows;
        end
    else
        rawOut = rawRows;
    end

    writetable(rawOut, excelFile, 'Sheet', rawSheet);
end
end


%% =========================================================
% EMAIL HELPER
% ==========================================================
function sendRunEmail(param, statusText, faultReason, faultVoltage_V, faultCurrent_A, ...
    totalRunTime_s, maxVoltageRecorded_V, maxCurrentRecorded_A)

if ~isfield(param, 'emailEnabled') || ~param.emailEnabled
    return;
end

if ~isfield(param, 'emailTo') || isempty(strtrim(param.emailTo))
    return;
end

subjectText = sprintf('Poling Run Result | %s | %s', param.RunID, char(statusText));

if strlength(faultReason) == 0
    faultReasonText = 'None';
else
    faultReasonText = char(faultReason);
end

bodyText = sprintf([ ...
    'Poling run finished.\r\n\r\n' ...
    'Run ID: %s\r\n' ...
    'Status: %s\r\n' ...
    'Draw No: %s\r\n' ...
    'Fiber No: %s\r\n' ...
    'Fiber Length (cm): %.4f\r\n' ...
    'Maximum Voltage (V): %.2f\r\n' ...
    'Total Run Time (s): %.2f\r\n' ...
    'Max Voltage Recorded (V): %.2f\r\n' ...
    'Max Current Recorded (A): %.12f\r\n' ...
    'Fault Reason: %s\r\n' ...
    'Fault Voltage (V): %.2f\r\n' ...
    'Fault Current (A): %.12f\r\n\r\n' ...
    'Attached file:\r\n' ...
    '- ZIP package with all run files\r\n'], ...
    param.RunID, ...
    char(statusText), ...
    param.drawNo, ...
    param.fiberNo, ...
    param.fiberLength_cm, ...
    param.maximumVoltage_V, ...
    totalRunTime_s, ...
    maxVoltageRecorded_V, ...
    maxCurrentRecorded_A, ...
    faultReasonText, ...
    faultVoltage_V, ...
    faultCurrent_A);

filesToZip = {};

if isfield(param, 'figFile') && isfile(param.figFile)
    filesToZip{end+1} = param.figFile;
end
if isfield(param, 'logTxtFile') && isfile(param.logTxtFile)
    filesToZip{end+1} = param.logTxtFile;
end
if isfield(param, 'matFile') && isfile(param.matFile)
    filesToZip{end+1} = param.matFile;
end
if isfield(param, 'pngFile') && isfile(param.pngFile)
    filesToZip{end+1} = param.pngFile;
end
if isfield(param, 'rawCsvFile') && isfile(param.rawCsvFile)
    filesToZip{end+1} = param.rawCsvFile;
end
if isfield(param, 'excelLogFile') && isfile(param.excelLogFile)
    filesToZip{end+1} = param.excelLogFile;
end

zipFile = fullfile(param.runFolder, [param.RunID '_EmailPackage.zip']);

if isfile(zipFile)
    try
        delete(zipFile);
    catch
    end
end

try
    if ~isempty(filesToZip)
        zip(zipFile, filesToZip);
    end
catch ME
    error('Could not create ZIP package for email: %s', ME.message);
end

% Small delay before sending email to allow files to finish writing/releasing
pause(3);

try
    outlook = actxserver('Outlook.Application');
    mailItem = outlook.CreateItem(0); % 0 = olMailItem

    mailItem.To = param.emailTo;
    mailItem.Subject = subjectText;
    mailItem.Body = bodyText;

    if isfile(zipFile)
        mailItem.Attachments.Add(zipFile);
    end

    try
        session = outlook.Session;
        accounts = session.Accounts;
        for k = 1:accounts.Count
            acct = accounts.Item(k);
            if strcmpi(char(acct.SmtpAddress), char(param.emailFrom))
                try
                    mailItem.SendUsingAccount = acct;
                catch
                end
                break
            end
        end
    catch
    end

    mailItem.Send;

catch ME
    error('Outlook COM email failed: %s', ME.message);
end
end

%% =========================================================
% KASA HELPERS - ADDED
% ==========================================================
function [status, output] = setKasaOutlet(param, action)
cmd = sprintf('\"%s\" --type strip --host %s --username \"%s\" --password \"%s\" %s --name \"%s\"', ...
    param.kasaExe, param.kasaHost, param.kasaUser, param.kasaPassword, lower(action), param.kasaOutlet);
[status, output] = system(cmd);
end

function safeKasaOff(param)
try
    if isfield(param, 'kasaEnabled') && param.kasaEnabled
        setKasaOutlet(param, 'off');
    end
catch
end
end

%% =========================================================
% GENERAL HELPERS
% ==========================================================
function ensureFolder(folderPath)
if ~exist(folderPath, 'dir')
    mkdir(folderPath);
end
end

function out = sanitizeText(in)
out = regexprep(char(string(in)), '[^\w\-\.]', '_');
end

function safeCleanup(VoltageSupply, param)
try
    if ~isempty(VoltageSupply)
        try
            if strcmpi(VoltageSupply.Status, 'open')
                try, fprintf(VoltageSupply, 'VSET 0'); catch, end
                try, fprintf(VoltageSupply, 'HVOF'); catch, end
                fclose(VoltageSupply);
            end
        catch
        end
        try, delete(VoltageSupply); catch, end
    end
catch
end

try
    if isfield(param, 'logFileID')
        if ~isempty(param.logFileID) && param.logFileID > 0
            fclose(param.logFileID);
        end
    end
catch
end
end