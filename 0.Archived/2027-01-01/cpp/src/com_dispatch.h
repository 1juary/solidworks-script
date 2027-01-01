#pragma once
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <oleauto.h>
#include <algorithm>
#include <iomanip>
#include <sstream>
#include <stdexcept>
#include <string>
#include <vector>

// Small owning Automation wrappers. No generated Python caches or compiler-specific imports.
namespace sw::com {
inline std::string utf8(const std::wstring& s) {
    if(s.empty())return {};
    int n=WideCharToMultiByte(CP_UTF8,WC_ERR_INVALID_CHARS,s.data(),static_cast<int>(s.size()),nullptr,0,nullptr,nullptr);
    if(!n)throw std::runtime_error("Invalid UTF-16 from COM");
    std::string out(n,'\0');WideCharToMultiByte(CP_UTF8,WC_ERR_INVALID_CHARS,s.data(),static_cast<int>(s.size()),out.data(),n,nullptr,nullptr);return out;
}
inline void checked(HRESULT hr,const std::string& context) {
    if(FAILED(hr)){std::ostringstream s;s<<context<<" (HRESULT 0x"<<std::hex<<static_cast<unsigned long>(hr)<<")";throw std::runtime_error(s.str());}
}
class Dispatch;
class Variant {
public:
    VARIANT v;
    Variant(){VariantInit(&v);}
    explicit Variant(double x):Variant(){v.vt=VT_R8;v.dblVal=x;}
    explicit Variant(int x):Variant(){v.vt=VT_I4;v.lVal=x;}
    explicit Variant(bool x):Variant(){v.vt=VT_BOOL;v.boolVal=x?VARIANT_TRUE:VARIANT_FALSE;}
    explicit Variant(const std::wstring& x):Variant(){v.vt=VT_BSTR;v.bstrVal=SysAllocStringLen(x.data(),static_cast<UINT>(x.size()));if(!v.bstrVal&&!x.empty())throw std::bad_alloc();}
    Variant(const Variant& other):Variant(){checked(VariantCopy(&v,const_cast<VARIANT*>(&other.v)),"VariantCopy");}
    Variant(Variant&& other) noexcept:v(other.v){VariantInit(&other.v);}
    Variant& operator=(Variant other) noexcept {std::swap(v,other.v);return *this;}
    ~Variant(){VariantClear(&v);}
    static Variant out(double& x){Variant r;r.v.vt=VT_R8|VT_BYREF;r.v.pdblVal=&x;return r;}
    static Variant out(long& x){Variant r;r.v.vt=VT_I4|VT_BYREF;r.v.plVal=&x;return r;}
    static Variant null_dispatch(){Variant r;r.v.vt=VT_DISPATCH;r.v.pdispVal=nullptr;return r;}
    bool empty()const{return v.vt==VT_EMPTY||v.vt==VT_NULL;}
    double number()const{Variant r;checked(VariantChangeType(&r.v,const_cast<VARIANT*>(&v),0,VT_R8),"Numeric COM result");return r.v.dblVal;}
    bool boolean()const{Variant r;checked(VariantChangeType(&r.v,const_cast<VARIANT*>(&v),0,VT_BOOL),"Boolean COM result");return r.v.boolVal!=VARIANT_FALSE;}
    std::wstring wstring()const{if(empty())return {};Variant r;checked(VariantChangeType(&r.v,const_cast<VARIANT*>(&v),0,VT_BSTR),"Text COM result");return {r.v.bstrVal,SysStringLen(r.v.bstrVal)};}
    std::vector<Variant> elements()const {
        if(empty())return {};
        if(!(v.vt&VT_ARRAY))throw std::runtime_error("Expected COM SAFEARRAY");
        auto* a=(v.vt&VT_BYREF)?*v.pparray:v.parray;
        if(!a)return {};
        if(SafeArrayGetDim(a)!=1)throw std::runtime_error("Expected one-dimensional SAFEARRAY");
        LONG lo=0,hi=-1;checked(SafeArrayGetLBound(a,1,&lo),"SAFEARRAY lower bound");checked(SafeArrayGetUBound(a,1,&hi),"SAFEARRAY upper bound");
        VARTYPE type=static_cast<VARTYPE>(v.vt&VT_TYPEMASK);
        if(type==VT_EMPTY)checked(SafeArrayGetVartype(a,&type),"SAFEARRAY type");
        std::vector<Variant> result;
        for(LONG i=lo;i<=hi;++i){Variant x;
            switch(type){
                case VT_VARIANT:checked(SafeArrayGetElement(a,&i,&x.v),"SAFEARRAY variant");break;
                case VT_R8:x.v.vt=VT_R8;checked(SafeArrayGetElement(a,&i,&x.v.dblVal),"SAFEARRAY double");break;
                case VT_DISPATCH:x.v.vt=VT_DISPATCH;checked(SafeArrayGetElement(a,&i,&x.v.pdispVal),"SAFEARRAY dispatch");break;
                case VT_UNKNOWN:x.v.vt=VT_UNKNOWN;checked(SafeArrayGetElement(a,&i,&x.v.punkVal),"SAFEARRAY unknown");break;
                case VT_BSTR:x.v.vt=VT_BSTR;checked(SafeArrayGetElement(a,&i,&x.v.bstrVal),"SAFEARRAY string");break;
                default:throw std::runtime_error("Unsupported SAFEARRAY element type");
            }result.push_back(std::move(x));
        }return result;
    }
    std::vector<double> numbers()const{std::vector<double> r;for(auto& x:elements())r.push_back(x.number());return r;}
    Dispatch dispatch()const;
};
class Dispatch {
    IDispatch* p_=nullptr;
public:
    Dispatch()=default;
    explicit Dispatch(IDispatch* p,bool add_ref=true):p_(p){if(p_&&add_ref)p_->AddRef();}
    Dispatch(const Dispatch& d):Dispatch(d.p_){}
    Dispatch(Dispatch&& d)noexcept:p_(d.p_){d.p_=nullptr;}
    Dispatch& operator=(Dispatch d)noexcept{std::swap(p_,d.p_);return *this;}
    ~Dispatch(){if(p_)p_->Release();}
    explicit operator bool()const{return p_!=nullptr;}
    Variant call(const wchar_t* name,std::vector<Variant> args={},WORD flags=DISPATCH_METHOD|DISPATCH_PROPERTYGET)const{
        if(!p_)throw std::runtime_error("Null COM object: "+utf8(name));
        LPOLESTR member=const_cast<LPOLESTR>(name);DISPID id=0;
        checked(p_->GetIDsOfNames(IID_NULL,&member,1,LOCALE_USER_DEFAULT,&id),"COM member "+utf8(name));
        std::reverse(args.begin(),args.end());
        // VARIANTs remain owned by args; the server may update only referenced output storage.
        std::vector<VARIANT> raw;for(auto& x:args)raw.push_back(x.v);
        DISPPARAMS params{};params.cArgs=static_cast<UINT>(raw.size());params.rgvarg=raw.data();
        Variant result;EXCEPINFO ex{};UINT arg_error=0;
        auto hr=p_->Invoke(id,IID_NULL,LOCALE_USER_DEFAULT,flags,&params,&result.v,&ex,&arg_error);
        if(FAILED(hr)&&ex.pfnDeferredFillIn)ex.pfnDeferredFillIn(&ex);
        std::string details=ex.bstrDescription?utf8(std::wstring(ex.bstrDescription,SysStringLen(ex.bstrDescription))):"";
        SysFreeString(ex.bstrSource);SysFreeString(ex.bstrDescription);SysFreeString(ex.bstrHelpFile);
        checked(hr,"COM "+utf8(name)+(details.empty()?"":": "+details));return result;
    }
};
inline Dispatch Variant::dispatch()const{
    if(empty())return {};
    if(v.vt==VT_DISPATCH)return Dispatch(v.pdispVal);
    if(v.vt==VT_UNKNOWN&&v.punkVal){IDispatch* p=nullptr;checked(v.punkVal->QueryInterface(IID_IDispatch,reinterpret_cast<void**>(&p)),"QueryInterface IDispatch");return Dispatch(p,false);}
    throw std::runtime_error("Expected COM object result");
}
class Apartment {
public:
    Apartment(){checked(CoInitializeEx(nullptr,COINIT_APARTMENTTHREADED),"Initialize COM apartment");}
    ~Apartment(){CoUninitialize();}
    Apartment(const Apartment&)=delete;
    Apartment& operator=(const Apartment&)=delete;
};
}
