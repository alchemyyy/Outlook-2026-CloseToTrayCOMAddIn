#include "AddInInterfaces.h"

#include <windows.h>

#include <cstdio>
#include <stdexcept>

namespace
{
constexpr CLSID OUTLOOK_CLOSE_TO_TRAY_CLASS_ID = {
    0xD36AFA27,
    0x325B,
    0x47AC,
    {0xA2, 0x4D, 0xEF, 0x92, 0x7B, 0x82, 0xF0, 0xC7}};

using DllCanUnloadNowFunction = HRESULT(STDAPICALLTYPE*)();
using DllGetClassObjectFunction = HRESULT(STDAPICALLTYPE*)(REFCLSID, REFIID, LPVOID*);

void Require(bool condition, const char* failureMessage)
{
    if (!condition)
    {
        throw std::runtime_error(failureMessage);
    }
}
}

int wmain(int argumentCount, wchar_t** arguments)
{
    Require(argumentCount == 2, "The COM server test requires the DLL path");

    HMODULE module = LoadLibraryW(arguments[1]);
    Require(module != nullptr, "LoadLibraryW failed");

    DllCanUnloadNowFunction canUnloadNow = reinterpret_cast<DllCanUnloadNowFunction>(
        GetProcAddress(module, "DllCanUnloadNow"));
    DllGetClassObjectFunction getClassObject = reinterpret_cast<DllGetClassObjectFunction>(
        GetProcAddress(module, "DllGetClassObject"));
    Require(canUnloadNow != nullptr, "DllCanUnloadNow is not exported");
    Require(getClassObject != nullptr, "DllGetClassObject is not exported");

    IClassFactory* classFactory = nullptr;
    HRESULT result = getClassObject(
        OUTLOOK_CLOSE_TO_TRAY_CLASS_ID,
        IID_IClassFactory,
        reinterpret_cast<void**>(&classFactory));
    Require(SUCCEEDED(result) && classFactory != nullptr, "DllGetClassObject failed");

    OutlookCloseToTray::IDTExtensibility2* addIn = nullptr;
    result = classFactory->CreateInstance(
        nullptr,
        __uuidof(OutlookCloseToTray::IDTExtensibility2),
        reinterpret_cast<void**>(&addIn));
    Require(SUCCEEDED(result) && addIn != nullptr, "IClassFactory::CreateInstance failed");

    UINT typeInfoCount = 1;
    result = addIn->GetTypeInfoCount(&typeInfoCount);
    Require(SUCCEEDED(result) && typeInfoCount == 0, "IDispatch::GetTypeInfoCount failed");

    LPOLESTR methodName = const_cast<LPOLESTR>(L"OnConnection");
    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    result = addIn->GetIDsOfNames(
        IID_NULL,
        &methodName,
        1,
        LOCALE_USER_DEFAULT,
        &dispatchIdentifier);
    Require(SUCCEEDED(result) && dispatchIdentifier == 1, "IDispatch::GetIDsOfNames failed");

    addIn->Release();
    classFactory->Release();
    Require(canUnloadNow() == S_OK, "DllCanUnloadNow reported outstanding COM objects");

    FreeLibrary(module);
    std::puts("COM server tests passed.");
    return 0;
}
