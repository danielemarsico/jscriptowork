$PSNativeCommandUseErrorActionPreference=$false; $repo=(Get-Location).Path; mkdir C:\w -Force|Out-Null
$srv=Start-Process python -ArgumentList "$repo\tmp-ci\server.py" -PassThru -NoNewWindow
[IO.File]::WriteAllBytes('C:\w\big.zip',(New-Object byte[] 20MB)); Start-Sleep 3
$ps=foreach($v in 'old','new'){ $f= if($v -eq 'old'){'tmp-ci\old.js'}else{'examples\share-folder.js'}
 $src=Get-Content $f -Raw; $src=$src.Substring(0,$src.IndexOf('// 1. Pick a folder'))
 foreach($m in 'fast','slow','late'){ $js="C:\w\$v-$m.js"
  $src+"`r`nvar t0=new Date();try{var r=upload_file('http://127.0.0.1:8099/$m','C:\\w\\big.zip',FILE_FIELD,FORM_FIELDS);log('OK '+r.status+' '+r.text);}catch(e){log('ERROR '+(e.number&65535)+' '+e.message);}log('seconds '+Math.round((new Date()-t0)/1000));" | Set-Content $js
  Start-Process cscript.exe -PassThru -NoNewWindow -ArgumentList '//nologo','bin\launcher.js',$js -RedirectStandardOutput "C:\w\$v-$m.txt" } }
foreach($u in 'https://litterbox.catbox.moe/','https://catbox.moe/'){ "$u : $(curl.exe -s -m 30 -o NUL -w '%{http_code} %{time_total}s %{errormsg}' $u)" }
$ps | Wait-Process -Timeout 150
foreach($v in 'old','new'){foreach($m in 'fast','slow','late'){ "$v $m : $((Get-Content "C:\w\$v-$m.txt" | Select-String 'OK|ERROR|seconds') -join ' | ')" }}
Stop-Process $srv.Id; exit 0
