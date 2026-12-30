# Rebuild everything the nightly reset deletes. Weights, code, results and logs are already on F:.
#   pwsh -ExecutionPolicy Bypass -File F:\seminar\code\SiamDT_MOT\restore_after_reset.ps1 [-WithTrain]
# Environment ~10 min; test data 3.6 GB (~15 min). -WithTrain also gets the training data (needed for local validation).
param([switch]$WithTrain)
$ErrorActionPreference = 'Stop'
$b = 'C:\Users\noapartosh01\siamdt_data\bsb'
New-Item -ItemType Directory -Force "$b\dl" | Out-Null
$files = @(@(16299533, 'Test'), @(16601508, 'BB2P_02_corrected'))
if ($WithTrain) { $files += , @(15853476, 'Train') }

$envJob = Start-Process pwsh -PassThru -NoNewWindow -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', 'F:\seminar\code\siamdt_setup\setup_siamdt_env.ps1'
$dl = foreach ($f in $files) {
    Start-Process curl.exe -PassThru -NoNewWindow -ArgumentList '-L', '--fail', '--retry', '10', '-C', '-', '-sS', '-o', "$b\dl\$($f[1]).zip", "https://zenodo.org/api/records/$($f[0])/files/$($f[1]).zip/content"
}
$dl | Wait-Process
foreach ($f in $files) {
    $m = (Invoke-RestMethod "https://zenodo.org/api/records/$($f[0])").files | Where-Object key -eq "$($f[1]).zip"
    $h = 'md5:' + (Get-FileHash "$b\dl\$($f[1]).zip" -Algorithm MD5).Hash.ToLower()
    if ($h -ne $m.checksum) { throw "$($f[1]).zip is damaged - delete it and run again" }
    New-Item -ItemType Directory -Force "$b\$($f[1])" | Out-Null
    tar.exe -xf "$b\dl\$($f[1]).zip" -C "$b\$($f[1])" --exclude '*.mp4'
}
# official fix: replace the whole BB2P_02 sequence (keep the original aside)
if (-not (Test-Path "$b\BB2P_02_original")) {
    New-Item -ItemType Directory "$b\BB2P_02_original" | Out-Null
    Move-Item "$b\Test\TestImages\BB2P_02" "$b\BB2P_02_original\images"
    Move-Item "$b\Test\TestLabels_FirstFrameOnly\BB2P_02.txt" "$b\BB2P_02_original\"
    $c = (Get-ChildItem "$b\BB2P_02_corrected" -Recurse -Filter 'BB2P_02.txt' | Select-Object -First 1).DirectoryName
    Copy-Item "$c\BB2P_02" "$b\Test\TestImages\BB2P_02" -Recurse
    Copy-Item "$c\BB2P_02.txt" "$b\Test\TestLabels_FirstFrameOnly\"
}
$envJob | Wait-Process
$n = (Get-ChildItem "$b\Test\TestImages" -Directory).Count
Write-Host "Ready. test videos: $n (must be 98). BB2P_02 frames: $((Get-ChildItem "$b\Test\TestImages\BB2P_02" -Filter *.jpg).Count) (must be 1240)"
