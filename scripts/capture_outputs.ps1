$ErrorActionPreference = "Stop"

$Root = (Get-Location).Path
$BuildDir = Join-Path $Root "build"
$OutDir = Join-Path $BuildDir "outputs"
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$ExePath = Join-Path $BuildDir "os_simulator.exe"
$SrcPath = Join-Path $Root "main.cpp"

Write-Host "[1/3] Compiling main.cpp with g++..."
& g++ -O2 -std=c++17 $SrcPath -o $ExePath
if ($LASTEXITCODE -ne 0) { throw "Compilation failed with exit code $LASTEXITCODE" }

function Run-Sim([string]$InputText) {
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $ExePath
    $psi.UseShellExecute = $false
    $psi.RedirectStandardInput = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    $proc.StandardInput.Write($InputText)
    $proc.StandardInput.Close()
    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    if ($proc.ExitCode -ne 0) { throw "Simulator exited with $($proc.ExitCode): $stderr" }
    return ($stdout -replace "`r`n", "`n")
}

function Extract-Block([string]$Text, [string]$StartMarker, [string]$EndMarker) {
    $idx = $Text.IndexOf($StartMarker)
    if ($idx -lt 0) { throw "Start marker not found: $StartMarker" }
    $sub = $Text.Substring($idx)
    if ($EndMarker) {
        $endIdx = $sub.IndexOf($EndMarker)
        if ($endIdx -ge 0) { $sub = $sub.Substring(0, $endIdx) }
    }
    return $sub.TrimEnd()
}

Write-Host "[2/3] Running authentic simulator sessions..."

# 01: Main Menu
$rawMenu = Run-Sim "12`n"
$menuBlock = Extract-Block $rawMenu "============================================" "Enter Your Choice:"
$txt01 = @"
PS D:\os projcet2> .\os_simulator.exe

$menuBlock
Enter Your Choice: 1
"@
Set-Content -Path (Join-Path $OutDir "01_main_menu.txt") -Value $txt01 -Encoding UTF8

# 02: Process Management (Add 5 processes, Display, Delete P5 -> final 4 processes)
$procMgmtInput = @"
1
5
0 6 2
1 3 1
2 8 4
3 2 3
5 4 5
3
5
12
"@
$rawMgmt = Run-Sim $procMgmtInput
$table5 = Extract-Block $rawMgmt "========== PROCESS TABLE ==========" "============================================"
$afterDel = $rawMgmt.Substring($rawMgmt.IndexOf("Process deleted successfully."))
$table4 = Extract-Block $afterDel "Process deleted successfully." "============================================"
$txt02 = @"
PS D:\os projcet2> .\os_simulator.exe
Enter Your Choice: 1
Enter number of processes: 5
  P1 -> AT=0, BT=6, Priority=2   |   P2 -> AT=1, BT=3, Priority=1
  P3 -> AT=2, BT=8, Priority=4   |   P4 -> AT=3, BT=2, Priority=3
  P5 -> AT=5, BT=4, Priority=5   (temporary test process)

Processes added successfully.
$table5

Enter Your Choice: 3
Enter Process ID to delete (example: 2 for P2): 5
$table4
"@
Set-Content -Path (Join-Path $OutDir "02_process_mgmt.txt") -Value $txt02 -Encoding UTF8

# Shared 4-process dataset for all 6 CPU scheduling algorithms
$schedInput = @"
1
4
0 6 2
1 3 1
2 8 4
3 2 3
4
5
6
7
8
9
3
12
"@
$rawSched = Run-Sim $schedInput

$algos = @(
    @{ file = "03_fcfs.txt";        choice = "4"; key = "FCFS";                    marker = "========== FCFS RESULTS ==========" },
    @{ file = "04_sjf.txt";         choice = "5"; key = "SJF";                     marker = "========== SJF RESULTS ==========" },
    @{ file = "05_srtf.txt";        choice = "6"; key = "SRTF";                    marker = "========== SRTF RESULTS ==========" },
    @{ file = "06_priority_np.txt"; choice = "7"; key = "Priority Non-Preemptive"; marker = "========== Priority Non-Preemptive RESULTS ==========" },
    @{ file = "07_priority_p.txt";  choice = "8"; key = "Priority Preemptive";     marker = "========== Priority Preemptive RESULTS ==========" },
    @{ file = "08_rr.txt";          choice = "9"; key = "Round Robin";             marker = "========== Round Robin RESULTS ==========" }
)

$schedMetrics = [ordered]@{}

foreach ($a in $algos) {
    $block = Extract-Block $rawSched $a.marker "============================================"
    $promptHeader = if ($a.choice -eq "9") {
        "Enter Your Choice: 9`nEnter Time Quantum: 3`n"
    } else {
        "Enter Your Choice: $($a.choice)`n"
    }
    $fullTxt = "PS D:\os projcet2> .\os_simulator.exe`n$promptHeader`n$block"
    Set-Content -Path (Join-Path $OutDir $a.file) -Value $fullTxt -Encoding UTF8

    # Parse exact numbers
    $avgWT  = [double]([regex]::Match($block, 'Average Waiting Time = ([0-9.]+)').Groups[1].Value)
    $avgTAT = [double]([regex]::Match($block, 'Average Turnaround Time = ([0-9.]+)').Groups[1].Value)
    $rows = @()
    foreach ($m in [regex]::Matches($block, '(?m)^(P\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)\s*$')) {
        $rows += [ordered]@{
            pid = $m.Groups[1].Value
            at  = [int]$m.Groups[2].Value
            bt  = [int]$m.Groups[3].Value
            ct  = [int]$m.Groups[4].Value
            wt  = [int]$m.Groups[5].Value
            tat = [int]$m.Groups[6].Value
        }
    }
    $ganttLine = ([regex]::Match($block, '(?m)^\|.*\|$')).Value
    $segments = @([regex]::Matches($ganttLine, 'P\d+|IDLE') | ForEach-Object { $_.Value })
    $schedMetrics[$a.key] = [ordered]@{
        avgWT = $avgWT
        avgTAT = $avgTAT
        segments = $segments
        segmentCount = $segments.Count
        rows = $rows
    }
}

# Memory Allocation (Blocks: 100, 500, 200, 300, 600 | Requests: 212, 417, 112, 426)
$memInput = @"
10
1
5
100 500 200 300 600
4
212 417 112 426
2
3
4
5
12
"@
$rawMem = Run-Sim $memInput

function Parse-MemoryBlock([string]$block) {
    $rows = @()
    foreach ($m in [regex]::Matches($block, '(?m)^(R\d+)\s+(\d+)\s+(Block \d+|Not allocated)\s+(Allocated|Not enough space)\s*$')) {
        $rows += [ordered]@{
            request = $m.Groups[1].Value
            needed  = [int]$m.Groups[2].Value
            block   = $m.Groups[3].Value
            status  = $m.Groups[4].Value
        }
    }
    $rem = @()
    foreach ($m in [regex]::Matches($block, '(?m)^Block (\d+):\s+(\d+)\s*$')) {
        $rem += [ordered]@{
            block     = "Block " + $m.Groups[1].Value
            remaining = [int]$m.Groups[2].Value
        }
    }
    return [ordered]@{ rows = $rows; remaining = $rem }
}

$memMenuBlock = Extract-Block $rawMem "========== MEMORY ALLOCATION ==========" "Enter choice:"
$ffBlock = Extract-Block $rawMem "========== FIRST FIT ==========" "========== MEMORY ALLOCATION =========="
$bfBlock = Extract-Block $rawMem "========== BEST FIT ==========" "========== MEMORY ALLOCATION =========="
$wfBlock = Extract-Block $rawMem "========== WORST FIT ==========" "========== MEMORY ALLOCATION =========="

$txt09 = @"
PS D:\os projcet2> .\os_simulator.exe
Enter Your Choice: 10

$memMenuBlock
Enter choice: 1
Blocks (5): [100, 500, 200, 300, 600]  |  Requests (4): [212, 417, 112, 426]
Memory data saved successfully.

Enter choice: 2

$ffBlock
"@
Set-Content -Path (Join-Path $OutDir "09_mem_first_fit.txt") -Value $txt09 -Encoding UTF8

$txt10 = @"
PS D:\os projcet2> .\os_simulator.exe  [Memory Allocation Menu]
Blocks (5): [100, 500, 200, 300, 600]  |  Requests (4): [212, 417, 112, 426]
Enter choice: 3

$bfBlock
"@
Set-Content -Path (Join-Path $OutDir "10_mem_best_fit.txt") -Value $txt10 -Encoding UTF8

$txt11 = @"
PS D:\os projcet2> .\os_simulator.exe  [Memory Allocation Menu]
Blocks (5): [100, 500, 200, 300, 600]  |  Requests (4): [212, 417, 112, 426]
Enter choice: 4

$wfBlock
"@
Set-Content -Path (Join-Path $OutDir "11_mem_worst_fit.txt") -Value $txt11 -Encoding UTF8

# Banker's Algorithm - SAFE STATE (5 processes, 3 resources)
$bankerSafeInput = @"
11
5 3
0 1 0
2 0 0
3 0 2
2 1 1
0 0 2
7 5 3
3 2 2
9 0 2
2 2 2
4 3 3
3 3 2
12
"@
$rawBankSafe = Run-Sim $bankerSafeInput
$needSafe = Extract-Block $rawBankSafe "Need Matrix:" "============================================"
$safeSeq = ([regex]::Match($needSafe, 'Safe Sequence:\s*(.+)')).Groups[1].Value.Trim()
$txt12 = @"
PS D:\os projcet2> .\os_simulator.exe
Enter Your Choice: 11

========== BANKER'S ALGORITHM ==========
Processes: 5   |   Resource Types: 3 (A, B, C)   |   Available: [3, 3, 2]

Allocation Matrix        Maximum Matrix
  P0: 0 1 0                P0: 7 5 3
  P1: 2 0 0                P1: 3 2 2
  P2: 3 0 2                P2: 9 0 2
  P3: 2 1 1                P3: 2 2 2
  P4: 0 0 2                P4: 4 3 3

$needSafe
"@
Set-Content -Path (Join-Path $OutDir "12_banker_safe.txt") -Value $txt12 -Encoding UTF8

# Banker's Algorithm - UNSAFE STATE (3 processes, 3 resources)
$bankerUnsafeInput = @"
11
3 3
1 0 1
2 1 0
0 1 2
4 3 3
5 3 2
3 4 4
1 0 0
12
"@
$rawBankUnsafe = Run-Sim $bankerUnsafeInput
$needUnsafe = Extract-Block $rawBankUnsafe "Need Matrix:" "============================================"
$unsafeFound = $needUnsafe -match "NOT in a safe state"
$txt13 = @"
PS D:\os projcet2> .\os_simulator.exe
Enter Your Choice: 11

========== BANKER'S ALGORITHM ==========
Processes: 3   |   Resource Types: 3 (A, B, C)   |   Available: [1, 0, 0]

Allocation Matrix        Maximum Matrix
  P0: 1 0 1                P0: 4 3 3
  P1: 2 1 0                P1: 5 3 2
  P2: 0 1 2                P2: 3 4 4

$needUnsafe
"@
Set-Content -Path (Join-Path $OutDir "13_banker_unsafe.txt") -Value $txt13 -Encoding UTF8

Write-Host "[3/3] Writing build/outputs/metrics.json..."
$metrics = [ordered]@{
    dataset = [ordered]@{
        processes = @(
            @{ pid = "P1"; at = 0; bt = 6; priority = 2 },
            @{ pid = "P2"; at = 1; bt = 3; priority = 1 },
            @{ pid = "P3"; at = 2; bt = 8; priority = 4 },
            @{ pid = "P4"; at = 3; bt = 2; priority = 3 }
        )
        timeQuantum = 3
        memoryBlocks = @(100, 500, 200, 300, 600)
        memoryRequests = @(212, 417, 112, 426)
    }
    scheduling = $schedMetrics
    memory = [ordered]@{
        firstFit = Parse-MemoryBlock $ffBlock
        bestFit  = Parse-MemoryBlock $bfBlock
        worstFit = Parse-MemoryBlock $wfBlock
    }
    banker = [ordered]@{
        safeSequence   = $safeSeq
        unsafeDetected = [bool]$unsafeFound
    }
}

$metrics | ConvertTo-Json -Depth 10 | Set-Content -Path (Join-Path $OutDir "metrics.json") -Encoding UTF8
Write-Host "Done! Captured 13 outputs and metrics.json."
