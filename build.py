"""Reproducible offline cross-build with x86-64 GCC and GNU binutils."""
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
import re
root=Path(__file__).resolve().parent
src=root/'src'
out=root/'dist/QC02.exe'
out.parent.mkdir(exist_ok=True)
with TemporaryDirectory() as d:
    def call(*args):
        run(args,cwd=d,check=True)
    host=src/'host.c'
    libs={}
    for dll,fn in re.findall(r'^API\((\w+),[^,]+,(\w+),',host.read_text(),re.M):
        libs.setdefault(dll,[]).append(fn)
    for dll,functions in libs.items():
        Path(d,dll+'.def').write_text('LIBRARY '+dll+'.dll\nEXPORTS\n'+'\n'.join(functions)+'\n')
        Path(d,'decl.s').write_text('\n'.join('.globl '+f+'\n'+f+': ret' for f in functions)+'\n')
        call('as','decl.s','-o','decl.o')
        call('ld','-mi386pep','--dll','--no-insert-timestamp','-o','stub.dll','--out-implib',dll+'.a',dll+'.def','decl.o')
    ps='\n'.join((src/f).read_text(encoding='utf-8-sig') for f in ('runtime.ps1','dashboard.ps1'))
    Path(d,'qc02.ps1').write_bytes(ps.encode('utf-8-sig'))
    Path(d,'data.s').write_text('.section .rdata,"a"\n.globl payload,payloadEnd\npayload: .incbin "qc02.ps1"\npayloadEnd:\n')
    call('as','data.s','-o','data.o')
    call('gcc','-c',host,'-o','host.o','-m64','-mabi=ms','-fshort-wchar','-mcmodel=large','-mno-red-zone','-fno-ident','-fno-pie','-ffreestanding','-fno-asynchronous-unwind-tables','-fno-stack-protector','-Wall','-Werror','-Os')
    call('ld','-mi386pep','--no-insert-timestamp','--subsystem','windows','--dynamicbase','--nxcompat','-s','-e','entry','-o',out,'host.o','data.o',*(k+'.a' for k in libs))
