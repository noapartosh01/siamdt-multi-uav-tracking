# Rebuild the SiamDT environment on D:\siamdt (D: is wiped every night on the lab machines).
# Takes ~5-10 minutes, needs only internet. No conda / CUDA toolkit / C++ compiler required.
#   powershell -ExecutionPolicy Bypass -File F:\seminar\code\siamdt_setup\setup_siamdt_env.ps1
#
# Why these versions:
#   * SiamDT's bundled mmdet 2.11 accepts mmcv-full 1.2.4 .. 1.4.0
#   * mmcv-full 1.4.0 has a prebuilt Windows wheel for cu111/torch1.8 (no compiling) -> torch 1.8.1+cu111, Python 3.8
#   * that wheel has no kernels for the RTX A4000 (sm_86) -> trackers/SiamDT/mmcv_gpu_patch.py
#   * timm 0.4.12: newer timm needs torch.fx (torch >= 1.10)
$ErrorActionPreference = 'Stop'
$R = 'D:\siamdt'
New-Item -ItemType Directory -Force "$R\dl" | Out-Null

if (-not (Test-Path "$R\py38\python.exe")) {
    Invoke-WebRequest https://www.python.org/ftp/python/3.8.10/python-3.8.10-amd64.exe -OutFile "$R\dl\py38.exe" -UseBasicParsing
    Start-Process "$R\dl\py38.exe" -Wait -ArgumentList '/quiet', 'InstallAllUsers=0', "TargetDir=$R\py38",
        'Include_launcher=0', 'PrependPath=0', 'Shortcuts=0', 'Include_test=0'
}
if (-not (Test-Path "$R\env\Scripts\python.exe")) { & "$R\py38\python.exe" -m venv "$R\env" }
$py = "$R\env\Scripts\python.exe"
& $py -m pip install -q --upgrade pip
& $py -m pip install -q torch==1.8.1+cu111 torchvision==0.9.1+cu111 -f https://download.pytorch.org/whl/torch_stable.html
& $py -m pip install -q mmcv-full==1.4.0 -f https://download.openmmlab.com/mmcv/dist/cu111/torch1.8.0/index.html
& $py -m pip install -q "numpy<1.24" matplotlib opencv-python shapely visdom yapf==0.40.1 pycocotools terminaltables timm==0.4.12

Push-Location F:\seminar\code\Anti-UAV410\trackers\SiamDT
& $py mmcv_gpu_patch.py   # prints nms / RoIAlign agreement between GPU (torchvision) and CPU (mmcv)
Pop-Location
Write-Host "Environment ready: $py"
