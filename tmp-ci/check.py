import os,sys,zipfile,subprocess
z=sys.argv[1]; pw=os.environ.get('JP','')
for i in zipfile.ZipFile(z).infolist(): print('  ',i.filename,'flags',i.flag_bits,'method',i.compress_type,'size',i.file_size)
S=r'C:\Program Files\7-Zip\7z.exe'
for label,p in (('right',pw),('wrong','nope')):
    r=subprocess.run([S,'t','-p'+p,z],capture_output=True,text=True,stdin=subprocess.DEVNULL)
    print('  7-Zip,',label,'password: exit',r.returncode)
