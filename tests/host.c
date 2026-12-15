// Exercise the actual launcher loop against simulated Win32 process handles.
#include <assert.h>
#include <setjmp.h>
#include <stdio.h>
#include <string.h>
#include <wchar.h>
#include "../src/host.c"
static jmp_buf done;
static D mem[16], launches, mode, notices, activated;
static U tick;
static W command[80];
static int result;
char payload[1];
__asm__(".globl payloadEnd\npayloadEnd=payload+1");
D GetModuleFileNameW(H a,W*b,D c){wcscpy(b,L"C:\\QC Test\\QC02.exe");return wcslen(b);}
D GetWindowsDirectoryW(W*a,D n){wcscpy(a,L"C:\\Windows");return wcslen(a);}
D GetTempPathW(D n,W*a){wcscpy(a,L"C:\\Temp\\");return wcslen(a);}
W *GetCommandLineW(void){return command;}
D SetEnvironmentVariableW(W*a,W*b){return 1;}
H CreateFileW(W*a,D b,D c,H d,D e,D f,H g){return (H)1;}
D ReadFile(H a,H b,D c,D*d,H e){static int i;*d=(i++%2==0);*(char*)b=0;return 1;}
D WriteFile(H a,H b,D c,D*d,H e){*d=c;return 1;}
D DeleteFileW(W*a){return 1;}
D CloseHandle(H a){return 1;}
H CreateFileMappingW(H a,H b,D c,D d,D e,W*f){return (H)1;}
H MapViewOfFile(H a,D b,D c,D d,U e){return mem;}
H CreateMutexW(H a,D b,W*c){return (H)1;}
H CreateEventW(H a,D b,D c,W*d){return (H)3;}
D SetEvent(H a){activated++;return 1;}
D GetLastError(void){return mode==4?183:0;}
D CreateProcessW(W*a,W*b,H c,H d,D e,D f,H g,W*h,SI*i,PI*j){
    assert(wcsstr(a,L"SysWOW64") && wcsstr(b,L"-STA -File \"C:\\Temp\\QC02-"));
    assert(!wcsstr(b,L"Bypass") && i->size==104);
    launches++;
    j->process=(H)(U)(wcsstr(b,L" Engine ")?2:1);
    if(mode==3)assert(wcsstr(b,L" Config "));
    return 1;
}
D WaitForSingleObject(H a,D ms){
    if(ms>=1000)return 0;
    if(a==(H)3)return 258;
    if(a==(H)2)return mode==1?0:258;
    assert(launches<15);
    if(mode==3 || mem[0]){mem[0]=1;return 0;}
    mem[6]=1;
    if(mode==2 && launches<=2){mem[3]=1;mem[4]=1;}
    if(mode==2 && launches>2)assert(mem[4]==1);
    if(!(launches%2) && mode!=1)mem[0]=1;
    return 258;
}
D TerminateProcess(H a,D b){return 1;}
U GetTickCount64(void){return tick;}
void Sleep(D n){tick+=n;}
void ExitProcess(D code){result=code;longjmp(done,1);}
int MessageBoxW(H a,W*b,W*c,D d){notices++;return 1;}
D RegOpenKeyExW(H a,W*b,D c,D d,H*e){*e=0;return d==513?0:1;}
D RegCloseKey(H a){return 1;}
D CoCreateGuid(H a){return 0;}
int StringFromGUID2(H a,W*b,int n){wcscpy(b,L"test");return 5;}
int main(void){
    for(mode=0;mode<=4;mode++){
        memset(mem,0,sizeof(mem));launches=notices=activated=0;tick=1;
        wcscpy(command,L"\"C:\\QC Test\\QC02.exe\"");
        if(mode==3)wcscat(command,L" /config");
        if(!setjmp(done))entry();
        assert(result==(mode==1));
        assert(notices==(mode==1));
        assert(launches==((D[]){2,8,4,1,0})[mode]);
        assert(activated==(mode==4));
    }
    puts("PASS: shutdown, recovery cap, pause across recovery, config-only, duplicate activation");
}
