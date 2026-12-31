import os,sys,pyzipper
z=sys.argv[1]; pw=os.environ.get('JP','')
def tryall(p):
    a=pyzipper.AESZipFile(z); a.setpassword(p.encode() or None)
    try: return {i.filename:a.read(i) for i in a.infolist() if not i.filename.endswith('/')}
    except Exception as e: return repr(e)[:90]
for i in pyzipper.AESZipFile(z).infolist(): print('  ',i.filename,'encrypted',bool(i.flag_bits&1),'size',i.file_size)
print('   right:',tryall(pw)); print('   wrong:',tryall('nope'))
