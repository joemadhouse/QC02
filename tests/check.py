from pathlib import Path
import hashlib, base64, re, subprocess
root=Path(__file__).resolve().parents[1]
exe=root/'dist/QC02.exe'
payload='\n'.join((root/'src'/p).read_text() for p in ['runtime.ps1','dashboard.ps1'])
assert exe.read_bytes().count(payload.encode('utf-8-sig'))==1
imports=subprocess.check_output(['objdump','-p',exe],text=True)
assert 'Windows GUI' in imports and 'PE32+' in imports
assert set(re.findall('DLL Name: (.*)',imports))=={'advapi32.dll','user32.dll','kernel32.dll','ole32.dll'}
salt,derived=re.search("Save-Key 'Verifier' '([^']+)'",payload)[1].split('.')
def check(pw):
    return hashlib.pbkdf2_hmac('sha1',pw,base64.b64decode(salt),210000,32)==base64.b64decode(derived)
assert check(b'0094') and not check(b'94') and not check(b'9999')
assert 'if(!(Show-ClosePrompt \'Stop\')){return}' in payload and 'if (Show-ClosePrompt)' in payload
assert 'if(!$admin){$tabControl.TabPages.Remove($tabSettings)}' in payload
assert 'Pulse 4 8' in payload and 'Pulse 8 4' in payload
assert 'if($script:failures -ge 3){30}else{5}' in payload
assert not re.search(r'(?i)\b(?:insert into|delete from|update receive|drop table)\b',payload)
orig=(root/'qc02.ps1').read_text(encoding='utf-8-sig')
for a,b in [('SELECT TOP $','DESC"'),('foreach ($row in $table.Rows)','} finally {'),('function Get-UidReceiveDateTime','function Show-ClearPrompt')]:
    i=orig.index(a)
    assert orig[i:orig.index(b,i)] in payload
print('PASS: image, exact payload, imports, password fixtures, gates, main SQL, filtering and history')
