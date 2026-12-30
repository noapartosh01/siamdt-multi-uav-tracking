param($images,$first,$out,$seqs)
$b='C:\Users\noapartosh01\siamdt_data'; Set-Location F:\seminar\code\SiamDT_MOT; New-Item -ItemType Directory -Force $out,"$b\runs\logs" | Out-Null
$n=Split-Path $out -Leaf
$ps=0..3 | ForEach-Object { $a=@('track_mot.py','--ckpt','F:\seminar\results\competition\siamdt_mot_fp16.pth','--images',$images,'--first',$first,'--out',$out,'--stride','4','--shard',"$_/4"); if($seqs){ $a+='--seqs'; $a+=$seqs.Split(',') }; Start-Process D:\siamdt\env\Scripts\python.exe -PassThru -NoNewWindow -RedirectStandardOutput "$b\runs\logs\$n$_.txt" -RedirectStandardError "$b\runs\logs\$n$_.err" -ArgumentList $a }
$ps | Wait-Process
"done $n files $(@(Get-ChildItem $out -Filter *.txt).Count) $(Get-Date -Format HH:mm)"
0..3 | ForEach-Object { Get-Content "$b\runs\logs\$n$_.err" -Tail 2 }
