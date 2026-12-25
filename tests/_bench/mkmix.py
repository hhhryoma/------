import glob,shutil,os,sys
dst=sys.argv[1]+'/'; os.makedirs(dst,exist_ok=True); n=0
for f in sorted(glob.glob('tests/fixtures/**/*.xls*',recursive=True)+glob.glob('docs/design-sample/**/*.xls*',recursive=True)+glob.glob('tests/_bench/mixed/*.xls*')):
    n+=1; shutil.copy(f,dst+'%03d_%s'%(n,os.path.basename(f)))
print(n)
