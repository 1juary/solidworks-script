#include "com_dispatch.h"
#include <iostream>
#include <stdexcept>
using namespace sw::com;
static void check(bool ok, const char* message) { if (!ok) throw std::runtime_error(message); }
class FakeDispatch final : public IDispatch {
    ULONG refs_ = 1;
public:
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID iid, void** p) override {
        if (!p) return E_POINTER; *p=nullptr;
        if (iid==IID_IUnknown || iid==IID_IDispatch) {*p=this;AddRef();return S_OK;}return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override {return ++refs_;}
    ULONG STDMETHODCALLTYPE Release() override {auto n=--refs_;if(!n)delete this;return n;}
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* p) override {*p=0;return S_OK;}
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT,LCID,ITypeInfo**) override {return E_NOTIMPL;}
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID,LPOLESTR* names,UINT,LCID,DISPID* id) override {
        if(wcscmp(names[0],L"Extreme")==0){*id=1;return S_OK;}
        if(wcscmp(names[0],L"Fail")==0){*id=2;return S_OK;}
        return DISP_E_UNKNOWNNAME;
    }
    HRESULT STDMETHODCALLTYPE Invoke(DISPID id,REFIID,LCID,WORD,DISPPARAMS* p,VARIANT* result,EXCEPINFO* ex,UINT*) override {
        if(id==2){ex->bstrDescription=SysAllocString(L"test diagnostic");return DISP_E_EXCEPTION;}
        if(p->cArgs!=3 || p->rgvarg[0].vt!=(VT_R8|VT_BYREF))return DISP_E_TYPEMISMATCH;
        *p->rgvarg[0].pdblVal=p->rgvarg[2].dblVal*10+p->rgvarg[1].dblVal;
        result->vt=VT_BOOL;result->boolVal=VARIANT_TRUE;return S_OK;
    }
};
int main(){try{
    Dispatch d(new FakeDispatch, false);
    double value=0;
    auto result=d.call(L"Extreme",{Variant(2.0),Variant(3.0),Variant::out(value)});
    check(result.boolean() && value==23,"reversed COM args and byref outputs");
    bool failed=false;
    try{d.call(L"Fail");}catch(const std::exception& e){failed=std::string(e.what()).find("test diagnostic")!=std::string::npos;}
    check(failed,"COM exception preserves description");
    Variant array;
    array.v.vt=VT_ARRAY|VT_R8;
    SAFEARRAYBOUND b{3,7};array.v.parray=SafeArrayCreate(VT_R8,1,&b);
    for(LONG i=7;i<10;++i){double x=i;SafeArrayPutElement(array.v.parray,&i,&x);}
    check(array.numbers()==std::vector<double>({7,8,9}),"SAFEARRAY nonzero lower bound");
    Variant original(std::wstring(L"中文"));Variant copy=original;
    check(copy.wstring()==L"中文","BSTR copies retain Unicode");
    Variant invalid(std::wstring(L"not numeric"));failed=false;
    try{invalid.number();}catch(...){failed=true;}
    check(failed,"invalid numeric conversion is rejected");
    std::cout<<"COM tests passed (5 cases)\n";return 0;
}catch(const std::exception& e){std::cerr<<e.what()<<'\n';return 1;}}
