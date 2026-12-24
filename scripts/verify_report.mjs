import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';

const ROOT = path.resolve(process.cwd());
const stageArgIdx = process.argv.indexOf('--stage');
const STAGE = stageArgIdx !== -1 ? process.argv[stageArgIdx + 1] : 'all';

let failures = 0;

function assert(cond, msg) {
  if (!cond) {
    console.error(`  [FAIL] ${msg}`);
    failures++;
  } else {
    console.log(`  [PASS] ${msg}`);
  }
}

function checkOutputs() {
  console.log('\n=== Stage: outputs ===');
  const expectedFiles = [
    '01_main_menu.txt',
    '02_process_mgmt.txt',
    '03_fcfs.txt',
    '04_sjf.txt',
    '05_srtf.txt',
    '06_priority_np.txt',
    '07_priority_p.txt',
    '08_rr.txt',
    '09_mem_first_fit.txt',
    '10_mem_best_fit.txt',
    '11_mem_worst_fit.txt',
    '12_banker_safe.txt',
    '13_banker_unsafe.txt',
  ];
  for (const f of expectedFiles) {
    const p = path.join(ROOT, 'build', 'outputs', f);
    const ok = fs.existsSync(p) && fs.readFileSync(p, 'utf8').trim().length > 40;
    assert(ok, `Captured transcript exists and is non-empty: ${f}`);
  }
  const metricsPath = path.join(ROOT, 'build', 'outputs', 'metrics.json');
  assert(fs.existsSync(metricsPath), 'Parsed metrics.json exists');
  if (fs.existsSync(metricsPath)) {
    const data = JSON.parse(fs.readFileSync(metricsPath, 'utf8').replace(/^\uFEFF/, ''));
    const algos = ['FCFS', 'SJF', 'SRTF', 'Priority Non-Preemptive', 'Priority Preemptive', 'Round Robin'];
    for (const a of algos) {
      const m = data.scheduling?.[a];
      assert(m && typeof m.avgWT === 'number' && typeof m.avgTAT === 'number', `Metrics parsed for ${a}: avgWT=${m?.avgWT}, avgTAT=${m?.avgTAT}`);
    }
    assert(data.banker?.safeSequence?.includes('->'), `Banker safe sequence parsed: ${data.banker?.safeSequence}`);
    assert(data.banker?.unsafeDetected === true, 'Banker unsafe state detected');
    assert(data.memory?.firstFit?.rows?.length >= 4, 'Memory First Fit rows parsed');
    assert(data.memory?.bestFit?.rows?.length >= 4, 'Memory Best Fit rows parsed');
    assert(data.memory?.worstFit?.rows?.length >= 4, 'Memory Worst Fit rows parsed');
  }
}

function readPngDimensions(filePath) {
  const buf = fs.readFileSync(filePath);
  const sig = buf.subarray(0, 8).toString('hex');
  if (sig !== '89504e470d0a1a0a') return null;
  return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
}

function checkVisuals() {
  console.log('\n=== Stage: visuals ===');
  const expectedPngs = [
    'term_01_menu.png',
    'term_02_process_mgmt.png',
    'term_03_fcfs.png',
    'term_04_sjf.png',
    'term_05_srtf.png',
    'term_06_priority_np.png',
    'term_07_priority_p.png',
    'term_08_rr.png',
    'term_09_mem_first_fit.png',
    'term_10_mem_best_fit.png',
    'term_11_mem_worst_fit.png',
    'term_12_banker_safe.png',
    'term_13_banker_unsafe.png',
    'chart_scheduling_comparison.png',
  ];
  for (const f of expectedPngs) {
    const p = path.join(ROOT, 'build', 'assets', f);
    if (!fs.existsSync(p)) {
      assert(false, `Visual PNG exists: ${f}`);
      continue;
    }
    const dim = readPngDimensions(p);
    assert(dim && dim.width >= 900 && dim.height >= 200, `Valid high-DPI PNG ${f} (${dim?.width}x${dim?.height})`);
  }
}

function checkPptx() {
  console.log('\n=== Stage: pptx ===');
  const pptxPath = path.join(ROOT, 'OS_Project_Report.pptx');
  assert(fs.existsSync(pptxPath), 'OS_Project_Report.pptx exists');
  if (!fs.existsSync(pptxPath)) return;

  const psScript = `
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [System.IO.Compression.ZipFile]::OpenRead('${pptxPath.replace(/'/g, "''")}')
$slides = @($z.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\\d+\\.xml$' } | Sort-Object { [int]([regex]::Match($_.Name, '\\d+').Value) })
$pres = (New-Object System.IO.StreamReader($z.GetEntry('ppt/presentation.xml').Open())).ReadToEnd()
$theme = (New-Object System.IO.StreamReader($z.GetEntry('ppt/theme/theme1.xml').Open())).ReadToEnd()
$allText = ""
$hasCopperplate = $false
$brokenRels = @()
$outOfBounds = @()
$emu = 914400.0
foreach ($s in $slides) {
  $sNum = [int]([regex]::Match($s.Name, '\\d+').Value)
  $rawXml = (New-Object System.IO.StreamReader($s.Open())).ReadToEnd()
  $allText += " " + $rawXml
  if ($rawXml -match 'Copperplate') { $hasCopperplate = $true }
  $xml = [xml]$rawXml
  $nsm = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
  $nsm.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
  $nsm.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
  foreach ($node in $xml.SelectNodes('//p:spTree/*', $nsm)) {
    if ($node.LocalName -notin @('sp','pic','graphicFrame')) { continue }
    $cnv = $node.SelectSingleNode('.//p:cNvPr', $nsm)
    if ($cnv -and $cnv.name -eq 'Background Frame') { continue }
    $off = $node.SelectSingleNode('.//a:off', $nsm)
    $ext = $node.SelectSingleNode('.//a:ext', $nsm)
    if (-not $off -or -not $ext) { continue }
    $x = [double]$off.x / $emu; $y = [double]$off.y / $emu
    $w = [double]$ext.cx / $emu; $h = [double]$ext.cy / $emu
    $x2 = $x + $w; $y2 = $y + $h
    $inBody  = ($x -ge 0.85 -and $x2 -le 6.65 -and $y -ge 1.80 -and $y2 -le 9.30)
    $inTitle = ($x -ge 1.46 -and $x2 -le 6.04 -and $y -ge 0.92 -and $y2 -le 1.86)
    $inCoverTop = ($sNum -eq 1 -and $x -ge 2.20 -and $x2 -le 5.30 -and $y -ge 0.90 -and $y2 -le 3.50)
    if (-not ($inBody -or $inTitle -or $inCoverTop)) {
      $outOfBounds += ("S" + $sNum + ":" + $cnv.name + "(" + [math]::Round($x,2) + "," + [math]::Round($y,2) + "->" + [math]::Round($x2,2) + "," + [math]::Round($y2,2) + ")")
    }
  }
  $relName = 'ppt/slides/_rels/' + $s.Name + '.rels'
  $relEntry = $z.GetEntry($relName)
  if ($relEntry) {
    $rxml = [xml](New-Object System.IO.StreamReader($relEntry.Open())).ReadToEnd()
    foreach ($r in $rxml.Relationships.Relationship) {
      $t = $r.Target -replace '^\\.\\./', 'ppt/'
      if (-not $z.GetEntry($t)) { $brokenRels += ($s.Name + '->' + $t) }
    }
  }
}
if ($theme -match 'Copperplate') { $hasCopperplate = $true }
$out = @{
  slideCount = $slides.Count
  isA4Portrait = ($pres -match 'cx="6858000"' -and $pres -match 'cy="9906000"')
  hasCopperplate = $hasCopperplate
  hasSegoeUI = ($theme -match 'Segoe UI' -and $allText -match 'Segoe UI')
  hasDoctor = ($allText -match 'Dr\\. Samar Ashraf')
  hasHeader = ($allText -match 'SECTION \\d+|REPORT NAVIGATION')
  hasFooter = ($allText -match 'Page \\d+ of 15|Operating Systems Project Report')
  hasReferences = ($allText -match 'Academic References|Silberschatz|Tanenbaum|Stallings')
  outOfBounds = $outOfBounds
  ids = @(
    ($allText -match '921230114'),
    ($allText -match '921230171'),
    ($allText -match '921240241'),
    ($allText -match '921240031'),
    ($allText -match '921230108')
  )
  brokenRels = $brokenRels
}
$z.Dispose()
$out | ConvertTo-Json -Compress
`;
  const raw = execFileSync('powershell.exe', ['-NoProfile', '-Command', psScript], { encoding: 'utf8' }).trim();
  const info = JSON.parse(raw);
  assert(info.slideCount === 15, `PPTX has 15 slides (got ${info.slideCount})`);
  assert(info.isA4Portrait === true, 'PPTX preserves A4 Portrait dimensions (6858000x9906000 EMU)');
  assert(info.hasCopperplate === false, 'Zero Copperplate legacy font occurrences');
  assert(info.hasSegoeUI === true, 'Clean Segoe UI typography applied');
  assert(info.hasDoctor === true, 'Dr. Samar Ashraf included');
  assert(info.ids.every(Boolean), 'All 5 team member student IDs included');
  assert(info.hasHeader === false, 'Zero page header strips across all slides');
  assert(info.hasFooter === false, 'Zero page footers across all slides');
  assert(info.hasReferences === false, 'Zero Academic References section');
  const oob = Array.isArray(info.outOfBounds) ? info.outOfBounds : (info.outOfBounds ? [info.outOfBounds] : []);
  assert(oob.length === 0, `All elements strictly inside pure-white safe zone (${oob.slice(0, 6).join(', ')})`);
  const br = Array.isArray(info.brokenRels) ? info.brokenRels : (info.brokenRels ? [info.brokenRels] : []);
  assert(br.length === 0, `Zero broken OOXML slide relationships (${br.join(', ')})`);
}

function checkPdf() {
  console.log('\n=== Stage: pdf ===');
  const pdfPath = path.join(ROOT, 'OS_Project_Report.pdf');
  assert(fs.existsSync(pdfPath), 'OS_Project_Report.pdf exists');
  if (fs.existsSync(pdfPath)) {
    const stat = fs.statSync(pdfPath);
    const header = fs.readFileSync(pdfPath).subarray(0, 5).toString('utf8');
    assert(header === '%PDF-' && stat.size > 100000, `Valid PDF file (${Math.round(stat.size / 1024)} KB)`);
  }
  for (let i = 1; i <= 15; i++) {
    const p = path.join(ROOT, 'build', 'previews', `Slide${i}.PNG`);
    assert(fs.existsSync(p), `Visual preview Slide${i}.PNG exists`);
  }
}

if (STAGE === 'outputs' || STAGE === 'all') checkOutputs();
if (STAGE === 'visuals' || STAGE === 'all') checkVisuals();
if (STAGE === 'pptx' || STAGE === 'all') checkPptx();
if (STAGE === 'pdf' || STAGE === 'all') checkPdf();

console.log(`\nSummary (${STAGE}): ${failures === 0 ? 'ALL PASSED' : `${failures} FAILED`}`);
process.exit(failures === 0 ? 0 : 1);
