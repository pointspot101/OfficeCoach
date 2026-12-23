#include <windows.h>
#include <stdio.h>
int main(int c,char**a){HMODULE m=LoadLibraryA(a[1]);auto f=(HRESULT(__stdcall*)())GetProcAddress(m,a[2]);printf("%s %p %08lx\n",a[2],(void*)m,f?f():-1);}
