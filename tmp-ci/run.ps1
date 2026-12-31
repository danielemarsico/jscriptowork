$ErrorActionPreference='Continue'; $PSNativeCommandUseErrorActionPreference=$false
pip install -q pyzipper 2>&1 | Out-Null; $repo=(Get-Location).Path; $w='C:\w'; mkdir $w -Force | Out-Null
$odd='C:\w\a & b 100% x!y (z)'; mkdir "$odd\sub" -Force | Out-Null
'top secret' | Set-Content "$odd\one.txt"; 'more' | Set-Content "$odd\sub\two.txt"; New-Item "$odd\empty.txt" -Force | Out-Null
mkdir C:\rootdir -Force | Out-Null; 'root' | Set-Content C:\rootdir\r.txt
$hard='p&a%PATH%!x! ^<"q" z\'
function S($w,$c,$t){ @{wait=$w;count=$c;type=$t} }
$F='Folder to share'; $P='Password (empty'; $A='Same password again'; $Y="Type 'yes'"
$cases=[ordered]@{
 hard=@{js="$repo\examples\share-folder.js";pw=$hard;s=@((S $F 1 $odd),(S $P 1 $hard),(S $A 1 $hard),(S $Y 1 'no'))}
 minified=@{js='';pw=$hard;s=@((S $F 1 $odd),(S $P 1 $hard),(S $A 1 $hard),(S $Y 1 'no'))}
 plainroot=@{js="$repo\examples\share-folder.js";pw='';s=@((S $F 1 'C:\rootdir'),(S $P 1 ''),(S $Y 1 'no'))}
 retry=@{js="$repo\examples\share-folder.js";pw='right one 1';s=@((S $F 1 'C:\rootdir'),(S $P 1 'right one 1'),(S $A 1 'wrong'),(S $P 2 ('caf'+[char]233)),(S $P 3 'right one 1'),(S $A 2 'right one 1'),(S $Y 1 'no'))}
 nopowershell=@{js="$repo\examples\share-folder.js";pw='seen pw';path="$env:SystemRoot\System32";s=@((S $F 1 'C:\rootdir'),(S 'WILL SHOW' 1 'seen pw'),(S 'WILL SHOW' 2 'seen pw'),(S $Y 1 'no'))}
}
node tools/package-release.mjs --version v0.0.0-test 2>&1 | Select-Object -Last 4
$z=Get-ChildItem release\*.zip; Expand-Archive $z C:\w\rel -Force
$cases.minified.js=(Get-ChildItem C:\w\rel -Recurse -Filter share-folder.js).FullName
git checkout -q -- dist
$procs=foreach($n in $cases.Keys){ $c=$cases[$n]; $t="C:\w\t-$n"; mkdir $t -Force|Out-Null
 ConvertTo-Json @($c.s) | Set-Content "$t.json"
 $run= if($n -eq 'minified'){"cscript.exe //nologo `"$($c.js)`""}else{"cscript.exe //nologo `"$repo\bin\launcher.js`" `"$($c.js)`""}
 $set="set `"TEMP=$t`"& set `"TMP=$t`"& "; if($c.path){$set+="set `"PATH=$($c.path)`"& "}
 "@echo off`r`n$($set -replace '& ',"`r`n")$run" | Set-Content "$t.cmd"
 Start-Process pwsh -PassThru -ArgumentList '-NoProfile','-File',"$repo\tmp-ci\drive.ps1",'-Cmd',"$t.cmd",'-AnswersFile',"$t.json",'-Out',"$t.txt" }
$procs | Wait-Process -Timeout 200
foreach($n in $cases.Keys){ $c=$cases[$n]; $t="C:\w\t-$n"; "################ $n"; Get-Content "$t.txt"
 $zip=Get-ChildItem $t -Filter *.zip; "zip count: $(@($zip).Count)"
 if($zip){ $env:JP=$c.pw; python tmp-ci/check.py $zip[0].FullName }
 if($c.pw -and $n -ne 'nopowershell'){ "password on screen: $((Get-Content "$t.txt" -Raw).Contains($c.pw))" } }
"################ zip_is_encrypted"
$src=Get-Content examples\share-folder.js -Raw; $src=$src.Substring(0,$src.IndexOf('// 1. Pick a folder'))
$tar="$env:SystemRoot\System32\tar.exe"
& $tar -acf C:\w\plain.zip -C C:\ rootdir; & $tar -acf C:\w\weak.zip --options zip:encryption=zipcrypt --passphrase x -C C:\ rootdir; & $tar -acf C:\w\aes.zip --options zip:encryption=aes256 --passphrase x -C C:\ rootdir
$src+"`r`nvar z=['plain','weak','aes'];for(var i=0;i<3;i++){log(z[i]+': '+zip_is_encrypted('C:\\w\\'+z[i]+'.zip'));}" | Set-Content C:\w\v.js
cscript //nologo bin\launcher.js C:\w\v.js
"################ library suites"
foreach($t in 'filesystem','system','base64'){ "== $t"; cscript //nologo bin\launcher.js bin\tests\test-$t.js 2>&1 | Select-String 'FAIL|PASSED|passed|error|VBArray' }
exit 0
