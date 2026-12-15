// QC02 Win64 supervisor. No CRT. Children are launched from the Windows directory.
// Imports are also the source for build.py's import libraries.
typedef unsigned int D;
typedef unsigned long long U;
typedef __WCHAR_TYPE__ W;
typedef void *H;
typedef struct { H process, thread; D pid, tid; } PI;
typedef struct { D size; W *reserved,*desktop,*title; D fields[8]; unsigned short show,pad; H extra,in,out,err; } SI;
_Static_assert(sizeof(SI)==104,"Win64 STARTUPINFO");
#define API(d,r,f,a) extern r f a
API(kernel32,D,GetModuleFileNameW,(H,W*,D));
API(kernel32,D,GetWindowsDirectoryW,(W*,D));
API(kernel32,D,GetTempPathW,(D,W*));
API(kernel32,W*,GetCommandLineW,(void));
API(kernel32,D,SetEnvironmentVariableW,(W*,W*));
API(kernel32,H,CreateFileW,(W*,D,D,H,D,D,H));
API(kernel32,D,ReadFile,(H,H,D,D*,H));
API(kernel32,D,WriteFile,(H,H,D,D*,H));
API(kernel32,D,DeleteFileW,(W*));
API(kernel32,D,CloseHandle,(H));
API(kernel32,H,CreateFileMappingW,(H,H,D,D,D,W*));
API(kernel32,H,MapViewOfFile,(H,D,D,D,U));
API(kernel32,H,CreateMutexW,(H,D,W*));
API(kernel32,H,CreateEventW,(H,D,D,W*));
API(kernel32,D,SetEvent,(H));
API(kernel32,D,GetLastError,(void));
API(kernel32,D,CreateProcessW,(W*,W*,H,H,D,D,H,W*,SI*,PI*));
API(kernel32,D,WaitForSingleObject,(H,D));
API(kernel32,D,TerminateProcess,(H,D));
API(kernel32,U,GetTickCount64,(void));
API(kernel32,void,Sleep,(D));
API(kernel32,void,ExitProcess,(D));
API(user32,int,MessageBoxW,(H,W*,W*,D));
API(advapi32,D,RegOpenKeyExW,(H,W*,D,D,H*));
API(advapi32,D,RegCloseKey,(H));
API(ole32,D,CoCreateGuid,(H));
API(ole32,int,StringFromGUID2,(H,W*,int));
extern char payload[],payloadEnd[];
static W script[600],exe[1024],shell[600],cmd[2048],windows[300],name[80];
static SI si;
static H scriptLock;
static char block[4096];
static volatile D *m;
static W *append(W *p,W *s){while(*s)*p++=*s++; *p=0;return p;}
static void finish(W *error){
    if(scriptLock && scriptLock!=(H)-1)CloseHandle(scriptLock);
    if(script[0])DeleteFileW(script);
    if(error)MessageBoxW(0,error,L"QC02",16);
    ExitProcess(error!=0);
}
static int ace(D view){
    H k;
    if(RegOpenKeyExW((H)-2147483646LL,L"SOFTWARE\\Classes\\Microsoft.ACE.OLEDB.12.0\\CLSID",0,view|1,&k))return 0;
    RegCloseKey(k);return 1;
}
static H start(W *role){
    PI pi;
    W *p=append(append(append(cmd,L"\""),shell),L"\" -NoLogo -NoProfile -NonInteractive -STA -File \"");
    append(append(append(append(append(p,script),L"\" "),role),L" "),name);
    si.size=sizeof(si);
    if(!CreateProcessW(shell,cmd,0,0,0,0x08000000,0,windows,&si,&pi))return 0;
    CloseHandle(pi.thread);
    return pi.process;
}
static void reap(H child){
    if(!child)return;
    if(WaitForSingleObject(child,4000)==258){
        TerminateProcess(child,2);
        WaitForSingleObject(child,3000);
    }
    CloseHandle(child);
}
void entry(void){
    W *a=GetCommandLineW();
    if(*a=='"'){a++;while(*a && *a!='"')a++;if(*a)a++;}
    else while(*a && *a!=' ')a++;
    while(*a==' ')a++;
    int config=*a=='/' && a[1]=='c';
    H activate=0;
    if(!config){
        activate=CreateEventW(0,0,0,L"Local\\QC02.Activate.2");
        H lock=CreateMutexW(0,1,L"Local\\QC02.Dashboard.2");
        if(!lock || GetLastError()==183){if(activate)SetEvent(activate);ExitProcess(0);}
    }
    D guid[4],len=GetModuleFileNameW(0,exe,1024);
    if(!len || len>=1024 || !SetEnvironmentVariableW(L"QC02_EXE",exe) ||
       CoCreateGuid(guid) || !StringFromGUID2(guid,append(name,L"QC02-"),40))ExitProcess(1);
    D n=GetWindowsDirectoryW(windows,300);
    if(!n || n>=300)ExitProcess(1);
    W *p=append(shell,windows);
    p=append(p,!ace(256)&&ace(512)?L"\\SysWOW64":L"\\System32");
    append(p,L"\\WindowsPowerShell\\v1.0\\powershell.exe");
    n=GetTempPathW(500,script);
    if(!n || n>=500)ExitProcess(1);
    append(append(script+n,name),L".ps1");
    H f=CreateFileW(script,0x40000000,0,0,1,0x80,0);
    if(f==(H)-1){script[0]=0;finish(L"Cannot create temporary QC02 script.");}
    D written=0,size=payloadEnd-payload;
    int ok=WriteFile(f,payload,size,&written,0);
    CloseHandle(f);
    if(!ok || written!=size)finish(L"Failed writing temporary script.");
    // Verify the extracted file while holding a deny-write/delete handle for all launches.
    scriptLock=CreateFileW(script,0x80000000,1,0,3,0x80,0);
    if(scriptLock==(H)-1)finish(L"Cannot lock the temporary script.");
    for(D offset=0;;){
        D got;
        if(!ReadFile(scriptLock,block,sizeof(block),&got,0) || got>size-offset)
            finish(L"Script read failed.");
        if(!got){
            if(offset!=size)finish(L"Incomplete script.");
            break;
        }
        for(D j=0;j<got;j++)if(block[j]!=payload[offset++])finish(L"Script integrity failure.");
    }
    H map=CreateFileMappingW((H)-1,0,4,0,33554432,name);
    if(!map || GetLastError()==183 || !(m=MapViewOfFile(map,6,0,0,0)))finish(L"Cannot allocate local IPC.");
    U attempts[3]={0,0,0};
    for(;;){
        for(int i=0;i<16;i++)if(i!=4 && i!=5)m[i]=0;
        H ui=start(config?L"Config":L"Dashboard");
        if(!ui)finish(L"Cannot start Windows PowerShell.");
        H worker=0;
        U closing=0;
        while(WaitForSingleObject(ui,250)==258){
            m[11]++;
            if(activate && !WaitForSingleObject(activate,0))m[7]=1;
            if(m[0]){
                if(!closing)closing=GetTickCount64();
                if(GetTickCount64()-closing>8000)break;
                continue;
            }
            if(config)continue;
            if(m[6] && !worker){
                worker=start(L"Engine");
                if(!worker)break;
            }
            if(m[3] || (worker && !WaitForSingleObject(worker,0)))break;
        }
        int normal=m[0]!=0;
        int ready=m[6]!=0;
        m[0]=1;
        reap(worker);reap(ui);
        if(normal)finish(0);
        if(!ready || config)finish(L"QC02 failed to initialise. Check Windows PowerShell 5.1, script policy and configuration.");
        U now=GetTickCount64();
        if(attempts[0] && now-attempts[0]<300000)finish(L"QC02 stopped after three recoveries in five minutes. Monitoring is OFF.");
        attempts[0]=attempts[1];attempts[1]=attempts[2];attempts[2]=now;
        m[5]++;
        Sleep(1500);
    }
}
