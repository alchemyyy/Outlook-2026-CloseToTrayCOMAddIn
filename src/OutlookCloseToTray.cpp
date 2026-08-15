#include "AddInInterfaces.h"
#include "ExplorerWindowHooks.h"
#include "TrayMenuHook.h"
#include "WindowPlacement.h"

#include <windows.h>

#include <ocidl.h>
#include <oleauto.h>

#include <atomic>
#include <cwchar>
#include <new>
#include <wrl/client.h>

namespace OutlookCloseToTray
{
namespace
{
using Microsoft::WRL::ComPtr;

constexpr CLSID OUTLOOK_CLOSE_TO_TRAY_CLASS_ID = {
    0xD36AFA27,
    0x325B,
    0x47AC,
    {0xA2, 0x4D, 0xEF, 0x92, 0x7B, 0x82, 0xF0, 0xC7}};

constexpr IID EXPLORERS_EVENTS_INTERFACE_ID = {
    0x00063078,
    0x0000,
    0x0000,
    {0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}};

constexpr IID APPLICATION_EVENTS_INTERFACE_ID = {
    0x0006302C,
    0x0000,
    0x0000,
    {0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46}};

constexpr DISPID DISPATCH_ID_ON_CONNECTION = 1;
constexpr DISPID DISPATCH_ID_ON_DISCONNECTION = 2;
constexpr DISPID DISPATCH_ID_ON_ADD_INS_UPDATE = 3;
constexpr DISPID DISPATCH_ID_ON_STARTUP_COMPLETE = 4;
constexpr DISPID DISPATCH_ID_BEGIN_SHUTDOWN = 5;
constexpr DISPID DISPATCH_ID_NEW_EXPLORER = 61441;
constexpr DISPID DISPATCH_ID_APPLICATION_QUIT = 61447;
constexpr LONG OUTLOOK_FOLDER_DISPLAY_NORMAL = 0;
constexpr LONG OUTLOOK_WINDOW_STATE_MAXIMIZED = 0;
constexpr LONG OUTLOOK_WINDOW_STATE_MINIMIZED = 1;
constexpr LONG OUTLOOK_WINDOW_STATE_NORMAL = 2;
constexpr LONG OUTLOOK_DEFAULT_FOLDER_INBOX = 6;
constexpr LONG OUTLOOK_DEFAULT_FOLDER_CALENDAR = 9;
constexpr UINT REPLACEMENT_SETTLE_DELAY_MILLISECONDS = 100;
constexpr UINT REOPEN_SETTLE_DELAY_MILLISECONDS = 1;

std::atomic<ULONG> s_liveComObjects{0};
std::atomic<ULONG> s_serverLocks{0};

HRESULT GetDispatchIdentifier(IDispatch* dispatch, const wchar_t* name, DISPID* dispatchIdentifier)
{
    if (dispatch == nullptr || name == nullptr || dispatchIdentifier == nullptr)
    {
        return E_POINTER;
    }

    LPOLESTR mutableName = const_cast<LPOLESTR>(name);
    return dispatch->GetIDsOfNames(
        IID_NULL,
        &mutableName,
        1,
        LOCALE_USER_DEFAULT,
        dispatchIdentifier);
}

HRESULT GetDispatchProperty(IDispatch* dispatch, const wchar_t* name, VARIANT* resultValue)
{
    if (resultValue == nullptr)
    {
        return E_POINTER;
    }

    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    HRESULT result = GetDispatchIdentifier(dispatch, name, &dispatchIdentifier);
    if (FAILED(result))
    {
        return result;
    }

    DISPPARAMS parameters{};
    VariantInit(resultValue);
    return dispatch->Invoke(
        dispatchIdentifier,
        IID_NULL,
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &parameters,
        resultValue,
        nullptr,
        nullptr);
}

HRESULT GetDispatchPropertyWithLongArgument(
    IDispatch* dispatch,
    const wchar_t* name,
    LONG argumentValue,
    VARIANT* resultValue)
{
    if (resultValue == nullptr)
    {
        return E_POINTER;
    }

    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    HRESULT result = GetDispatchIdentifier(dispatch, name, &dispatchIdentifier);
    if (FAILED(result))
    {
        return result;
    }

    VARIANTARG argument{};
    argument.vt = VT_I4;
    argument.lVal = argumentValue;

    DISPPARAMS parameters{};
    parameters.rgvarg = &argument;
    parameters.cArgs = 1;

    VariantInit(resultValue);
    return dispatch->Invoke(
        dispatchIdentifier,
        IID_NULL,
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &parameters,
        resultValue,
        nullptr,
        nullptr);
}

HRESULT SetDispatchObjectProperty(IDispatch* dispatch, const wchar_t* name, IDispatch* propertyValue)
{
    if (dispatch == nullptr || propertyValue == nullptr)
    {
        return E_POINTER;
    }

    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    HRESULT result = GetDispatchIdentifier(dispatch, name, &dispatchIdentifier);
    if (FAILED(result))
    {
        return result;
    }

    VARIANTARG value{};
    value.vt = VT_DISPATCH;
    value.pdispVal = propertyValue;

    DISPID namedArgument = DISPID_PROPERTYPUT;
    DISPPARAMS parameters{};
    parameters.rgvarg = &value;
    parameters.rgdispidNamedArgs = &namedArgument;
    parameters.cArgs = 1;
    parameters.cNamedArgs = 1;

    return dispatch->Invoke(
        dispatchIdentifier,
        IID_NULL,
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYPUTREF,
        &parameters,
        nullptr,
        nullptr,
        nullptr);
}

HRESULT SetDispatchLongProperty(IDispatch* dispatch, const wchar_t* name, LONG propertyValue)
{
    if (dispatch == nullptr)
    {
        return E_POINTER;
    }

    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    HRESULT result = GetDispatchIdentifier(dispatch, name, &dispatchIdentifier);
    if (FAILED(result))
    {
        return result;
    }

    VARIANTARG value{};
    value.vt = VT_I4;
    value.lVal = propertyValue;

    DISPID namedArgument = DISPID_PROPERTYPUT;
    DISPPARAMS parameters{};
    parameters.rgvarg = &value;
    parameters.rgdispidNamedArgs = &namedArgument;
    parameters.cArgs = 1;
    parameters.cNamedArgs = 1;

    return dispatch->Invoke(
        dispatchIdentifier,
        IID_NULL,
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYPUT,
        &parameters,
        nullptr,
        nullptr,
        nullptr);
}

HRESULT InvokeDispatchMethod(
    IDispatch* dispatch,
    const wchar_t* name,
    VARIANTARG* arguments,
    UINT argumentCount,
    VARIANT* resultValue)
{
    DISPID dispatchIdentifier = DISPID_UNKNOWN;
    HRESULT result = GetDispatchIdentifier(dispatch, name, &dispatchIdentifier);
    if (FAILED(result))
    {
        return result;
    }

    DISPPARAMS parameters{};
    parameters.rgvarg = arguments;
    parameters.cArgs = argumentCount;
    if (resultValue != nullptr)
    {
        VariantInit(resultValue);
    }

    return dispatch->Invoke(
        dispatchIdentifier,
        IID_NULL,
        LOCALE_USER_DEFAULT,
        DISPATCH_METHOD,
        &parameters,
        resultValue,
        nullptr,
        nullptr);
}

HRESULT CopyDispatchFromVariant(const VARIANT& sourceValue, ComPtr<IDispatch>* dispatch)
{
    if (dispatch == nullptr)
    {
        return E_POINTER;
    }

    dispatch->Reset();
    const VARIANT* currentValue = &sourceValue;
    while (currentValue->vt == (VT_VARIANT | VT_BYREF) && currentValue->pvarVal != nullptr)
    {
        currentValue = currentValue->pvarVal;
    }

    switch (currentValue->vt)
    {
    case VT_DISPATCH:
        if (currentValue->pdispVal == nullptr)
        {
            return E_NOINTERFACE;
        }
        *dispatch = currentValue->pdispVal;
        return S_OK;

    case VT_DISPATCH | VT_BYREF:
        if (currentValue->ppdispVal == nullptr || *currentValue->ppdispVal == nullptr)
        {
            return E_NOINTERFACE;
        }
        *dispatch = *currentValue->ppdispVal;
        return S_OK;

    case VT_UNKNOWN:
        if (currentValue->punkVal == nullptr)
        {
            return E_NOINTERFACE;
        }
        return currentValue->punkVal->QueryInterface(IID_PPV_ARGS(dispatch->ReleaseAndGetAddressOf()));

    case VT_UNKNOWN | VT_BYREF:
        if (currentValue->ppunkVal == nullptr || *currentValue->ppunkVal == nullptr)
        {
            return E_NOINTERFACE;
        }
        return (*currentValue->ppunkVal)->QueryInterface(IID_PPV_ARGS(dispatch->ReleaseAndGetAddressOf()));

    default:
        return DISP_E_TYPEMISMATCH;
    }
}

HRESULT VariantToLong(const VARIANT& sourceValue, LONG* longValue)
{
    if (longValue == nullptr)
    {
        return E_POINTER;
    }

    VARIANT independentValue{};
    HRESULT result = VariantCopyInd(&independentValue, const_cast<VARIANT*>(&sourceValue));
    if (FAILED(result))
    {
        return result;
    }

    VARIANT convertedValue{};
    result = VariantChangeType(&convertedValue, &independentValue, 0, VT_I4);
    VariantClear(&independentValue);
    if (FAILED(result))
    {
        return result;
    }

    *longValue = convertedValue.lVal;
    VariantClear(&convertedValue);
    return S_OK;
}

struct ExplorerGeometry
{
    LONG left = 0;
    LONG top = 0;
    LONG width = 0;
    LONG height = 0;
};

HRESULT GetDispatchLongProperty(IDispatch* dispatch, const wchar_t* name, LONG* propertyValue)
{
    if (propertyValue == nullptr)
    {
        return E_POINTER;
    }

    VARIANT value{};
    HRESULT result = GetDispatchProperty(dispatch, name, &value);
    if (FAILED(result))
    {
        return result;
    }

    result = VariantToLong(value, propertyValue);
    VariantClear(&value);
    return result;
}

HRESULT CaptureExplorerGeometry(IDispatch* explorer, ExplorerGeometry* geometry)
{
    if (explorer == nullptr || geometry == nullptr)
    {
        return E_POINTER;
    }

    ExplorerGeometry capturedGeometry{};
    HRESULT result = GetDispatchLongProperty(explorer, L"Left", &capturedGeometry.left);
    if (FAILED(result))
    {
        return result;
    }

    result = GetDispatchLongProperty(explorer, L"Top", &capturedGeometry.top);
    if (FAILED(result))
    {
        return result;
    }

    result = GetDispatchLongProperty(explorer, L"Width", &capturedGeometry.width);
    if (FAILED(result))
    {
        return result;
    }

    result = GetDispatchLongProperty(explorer, L"Height", &capturedGeometry.height);
    if (FAILED(result))
    {
        return result;
    }

    if (capturedGeometry.width <= 0 || capturedGeometry.height <= 0)
    {
        return E_INVALIDARG;
    }

    *geometry = capturedGeometry;
    return S_OK;
}

HRESULT ApplyExplorerGeometry(IDispatch* explorer, const ExplorerGeometry& geometry)
{
    if (explorer == nullptr || geometry.width <= 0 || geometry.height <= 0)
    {
        return E_INVALIDARG;
    }

    HRESULT result = SetDispatchLongProperty(
        explorer,
        L"WindowState",
        OUTLOOK_WINDOW_STATE_NORMAL);
    if (FAILED(result))
    {
        return result;
    }

    result = SetDispatchLongProperty(explorer, L"Width", geometry.width);
    if (FAILED(result))
    {
        return result;
    }

    result = SetDispatchLongProperty(explorer, L"Height", geometry.height);
    if (FAILED(result))
    {
        return result;
    }

    result = SetDispatchLongProperty(explorer, L"Left", geometry.left);
    if (FAILED(result))
    {
        return result;
    }

    return SetDispatchLongProperty(explorer, L"Top", geometry.top);
}

bool ShouldRestoreMaximized(const WINDOWPLACEMENT& windowPlacement) noexcept
{
    return windowPlacement.showCmd == SW_SHOWMAXIMIZED ||
        (windowPlacement.flags & WPF_RESTORETOMAXIMIZED) != 0;
}

class OutlookCloseToTrayAddIn final : public IDTExtensibility2
{
private:
    class ExplorersEventSink final : public IDispatch
    {
    public:
        explicit ExplorersEventSink(OutlookCloseToTrayAddIn* owner) noexcept;
        ExplorersEventSink(const ExplorersEventSink&) = delete;
        ExplorersEventSink& operator=(const ExplorersEventSink&) = delete;
        ~ExplorersEventSink() noexcept;

        HRESULT STDMETHODCALLTYPE QueryInterface(REFIID interfaceId, void** object) override;
        ULONG STDMETHODCALLTYPE AddRef() override;
        ULONG STDMETHODCALLTYPE Release() override;
        HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* typeInfoCount) override;
        HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT typeInfoIndex, LCID localeId, ITypeInfo** typeInfo) override;
        HRESULT STDMETHODCALLTYPE GetIDsOfNames(
            REFIID interfaceId,
            LPOLESTR* names,
            UINT nameCount,
            LCID localeId,
            DISPID* dispatchIdentifiers) override;
        HRESULT STDMETHODCALLTYPE Invoke(
            DISPID dispatchIdentifier,
            REFIID interfaceId,
            LCID localeId,
            WORD flags,
            DISPPARAMS* parameters,
            VARIANT* resultValue,
            EXCEPINFO* exceptionInformation,
            UINT* argumentErrorIndex) override;

    private:
        std::atomic<ULONG> referenceCount_{1};
        OutlookCloseToTrayAddIn* owner_;
    };

    class ApplicationEventSink final : public IDispatch
    {
    public:
        explicit ApplicationEventSink(OutlookCloseToTrayAddIn* owner) noexcept;
        ApplicationEventSink(const ApplicationEventSink&) = delete;
        ApplicationEventSink& operator=(const ApplicationEventSink&) = delete;
        ~ApplicationEventSink() noexcept;

        HRESULT STDMETHODCALLTYPE QueryInterface(REFIID interfaceId, void** object) override;
        ULONG STDMETHODCALLTYPE AddRef() override;
        ULONG STDMETHODCALLTYPE Release() override;
        HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* typeInfoCount) override;
        HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT typeInfoIndex, LCID localeId, ITypeInfo** typeInfo) override;
        HRESULT STDMETHODCALLTYPE GetIDsOfNames(
            REFIID interfaceId,
            LPOLESTR* names,
            UINT nameCount,
            LCID localeId,
            DISPID* dispatchIdentifiers) override;
        HRESULT STDMETHODCALLTYPE Invoke(
            DISPID dispatchIdentifier,
            REFIID interfaceId,
            LCID localeId,
            WORD flags,
            DISPPARAMS* parameters,
            VARIANT* resultValue,
            EXCEPINFO* exceptionInformation,
            UINT* argumentErrorIndex) override;

    private:
        std::atomic<ULONG> referenceCount_{1};
        OutlookCloseToTrayAddIn* owner_;
    };

public:
    OutlookCloseToTrayAddIn() noexcept;
    OutlookCloseToTrayAddIn(const OutlookCloseToTrayAddIn&) = delete;
    OutlookCloseToTrayAddIn& operator=(const OutlookCloseToTrayAddIn&) = delete;
    ~OutlookCloseToTrayAddIn() noexcept;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID interfaceId, void** object) override;
    ULONG STDMETHODCALLTYPE AddRef() override;
    ULONG STDMETHODCALLTYPE Release() override;
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* typeInfoCount) override;
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT typeInfoIndex, LCID localeId, ITypeInfo** typeInfo) override;
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(
        REFIID interfaceId,
        LPOLESTR* names,
        UINT nameCount,
        LCID localeId,
        DISPID* dispatchIdentifiers) override;
    HRESULT STDMETHODCALLTYPE Invoke(
        DISPID dispatchIdentifier,
        REFIID interfaceId,
        LCID localeId,
        WORD flags,
        DISPPARAMS* parameters,
        VARIANT* resultValue,
        EXCEPINFO* exceptionInformation,
        UINT* argumentErrorIndex) override;

    HRESULT STDMETHODCALLTYPE OnConnection(
        IDispatch* application,
        ExtConnectMode connectMode,
        IDispatch* addInInstance,
        SAFEARRAY** custom) override;
    HRESULT STDMETHODCALLTYPE OnDisconnection(ExtDisconnectMode removeMode, SAFEARRAY** custom) override;
    HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY** custom) override;
    HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY** custom) override;
    HRESULT STDMETHODCALLTYPE BeginShutdown(SAFEARRAY** custom) override;

private:
    static void BeforeExplorerCloseCallback(HWND windowHandle, void* callbackData) noexcept;
    static void AfterExplorerCloseCallback(HWND windowHandle, void* callbackData) noexcept;
    static void DeferredReplacementCallback(HWND windowHandle, void* callbackData) noexcept;
    static void ApplicationQuitCallback(HWND windowHandle, void* callbackData) noexcept;
    static void TrayQuitRequestCallback(void* callbackData) noexcept;

    HRESULT ConnectApplicationEvents();
    HRESULT ConnectToExplorers(IDispatch* application);
    HRESULT ConnectExplorerEvents();
    HRESULT AttachExistingExplorers();
    HRESULT AttachExplorer(IDispatch* explorer);
    HRESULT HandleNewExplorer(IDispatch* explorer);
    HRESULT GetExplorerCount(LONG* explorerCount);
    HRESULT GetExplorerAt(LONG explorerIndex, ComPtr<IDispatch>* explorer);
    HRESULT GetExplorerWindow(IDispatch* explorer, HWND* windowHandle);
    HRESULT FindExplorerByWindow(HWND windowHandle, ComPtr<IDispatch>* explorer);
    HRESULT GetDefaultFolder(LONG folderType, ComPtr<IDispatch>* folder);
    HRESULT CreateExplorerForFolder(IDispatch* folder, ComPtr<IDispatch>* explorer);
    HRESULT CreateMinimizedReplacement(HWND closingWindowHandle);
    HRESULT EnsureTrayMenuHook() noexcept;
    void BeforeExplorerClose(HWND windowHandle) noexcept;
    void AfterExplorerClose(HWND windowHandle) noexcept;
    void FinishDeferredWindow(HWND windowHandle) noexcept;
    void FinishReplacement(HWND windowHandle) noexcept;
    void FinishReopen(HWND windowHandle) noexcept;
    void ClearTrayAnchor() noexcept;
    void ClearPendingReopen() noexcept;
    void RequestApplicationQuitFromTray() noexcept;
    void QuitApplication() noexcept;
    void MarkShuttingDown() noexcept;
    void Disconnect() noexcept;

    std::atomic<ULONG> referenceCount_{1};
    ComPtr<IDispatch> application_;
    ComPtr<IConnectionPoint> applicationConnectionPoint_;
    ComPtr<ApplicationEventSink> applicationEventSink_;
    DWORD applicationEventCookie_ = 0;
    ComPtr<IDispatch> explorers_;
    ComPtr<IConnectionPoint> explorersConnectionPoint_;
    ComPtr<ExplorersEventSink> explorersEventSink_;
    DWORD explorersEventCookie_ = 0;
    ComPtr<IDispatch> pendingReplacementExplorer_;
    ComPtr<IDispatch> pendingReplacementFolder_;
    HWND pendingClosingWindowHandle_ = nullptr;
    HWND pendingReplacementWindowHandle_ = nullptr;
    WINDOWPLACEMENT pendingReplacementWindowPlacement_{};
    ExplorerGeometry pendingReplacementGeometry_{};
    bool hasPendingReplacementWindowPlacement_ = false;
    ComPtr<IDispatch> trayAnchorExplorer_;
    ComPtr<IDispatch> trayAnchorFolder_;
    HWND trayAnchorWindowHandle_ = nullptr;
    WINDOWPLACEMENT trayAnchorWindowPlacement_{};
    ExplorerGeometry trayAnchorGeometry_{};
    bool hasTrayAnchorPlacement_ = false;
    ComPtr<IDispatch> pendingReopenExplorer_;
    HWND pendingReopenWindowHandle_ = nullptr;
    bool isShuttingDown_ = false;
    ExplorerWindowHooks windowHooks_;
    TrayMenuHook trayMenuHook_;
};

OutlookCloseToTrayAddIn::ExplorersEventSink::ExplorersEventSink(OutlookCloseToTrayAddIn* owner) noexcept
    : owner_(owner)
{
    ++s_liveComObjects;
}

OutlookCloseToTrayAddIn::ExplorersEventSink::~ExplorersEventSink() noexcept
{
    --s_liveComObjects;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::QueryInterface(
    REFIID interfaceId,
    void** object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }

    *object = nullptr;
    if (InlineIsEqualGUID(interfaceId, IID_IUnknown) ||
        InlineIsEqualGUID(interfaceId, IID_IDispatch) ||
        InlineIsEqualGUID(interfaceId, EXPLORERS_EVENTS_INTERFACE_ID))
    {
        *object = static_cast<IDispatch*>(this);
        AddRef();
        return S_OK;
    }

    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::AddRef()
{
    return ++referenceCount_;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::Release()
{
    ULONG remainingReferences = --referenceCount_;
    if (remainingReferences == 0)
    {
        delete this;
    }
    return remainingReferences;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::GetTypeInfoCount(UINT* typeInfoCount)
{
    if (typeInfoCount == nullptr)
    {
        return E_POINTER;
    }

    *typeInfoCount = 0;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::GetTypeInfo(
    UINT typeInfoIndex,
    LCID localeId,
    ITypeInfo** typeInfo)
{
    UNREFERENCED_PARAMETER(typeInfoIndex);
    UNREFERENCED_PARAMETER(localeId);
    if (typeInfo != nullptr)
    {
        *typeInfo = nullptr;
    }
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::GetIDsOfNames(
    REFIID interfaceId,
    LPOLESTR* names,
    UINT nameCount,
    LCID localeId,
    DISPID* dispatchIdentifiers)
{
    UNREFERENCED_PARAMETER(localeId);
    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (names == nullptr || dispatchIdentifiers == nullptr)
    {
        return E_POINTER;
    }
    if (nameCount != 1 || names[0] == nullptr || _wcsicmp(names[0], L"NewExplorer") != 0)
    {
        return DISP_E_UNKNOWNNAME;
    }

    dispatchIdentifiers[0] = DISPATCH_ID_NEW_EXPLORER;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ExplorersEventSink::Invoke(
    DISPID dispatchIdentifier,
    REFIID interfaceId,
    LCID localeId,
    WORD flags,
    DISPPARAMS* parameters,
    VARIANT* resultValue,
    EXCEPINFO* exceptionInformation,
    UINT* argumentErrorIndex)
{
    UNREFERENCED_PARAMETER(localeId);
    UNREFERENCED_PARAMETER(flags);
    UNREFERENCED_PARAMETER(exceptionInformation);
    UNREFERENCED_PARAMETER(argumentErrorIndex);

    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (dispatchIdentifier != DISPATCH_ID_NEW_EXPLORER)
    {
        return DISP_E_MEMBERNOTFOUND;
    }
    if (parameters == nullptr || parameters->cArgs < 1)
    {
        return DISP_E_BADPARAMCOUNT;
    }
    if (resultValue != nullptr)
    {
        VariantInit(resultValue);
    }

    ComPtr<IDispatch> explorer;
    HRESULT result = CopyDispatchFromVariant(parameters->rgvarg[0], &explorer);
    if (FAILED(result))
    {
        return result;
    }

    result = owner_->HandleNewExplorer(explorer.Get());
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to handle a newly created Explorer window.\n");
    }
    return S_OK;
}

OutlookCloseToTrayAddIn::ApplicationEventSink::ApplicationEventSink(OutlookCloseToTrayAddIn* owner) noexcept
    : owner_(owner)
{
    ++s_liveComObjects;
}

OutlookCloseToTrayAddIn::ApplicationEventSink::~ApplicationEventSink() noexcept
{
    --s_liveComObjects;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::QueryInterface(
    REFIID interfaceId,
    void** object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }

    *object = nullptr;
    if (InlineIsEqualGUID(interfaceId, IID_IUnknown) ||
        InlineIsEqualGUID(interfaceId, IID_IDispatch) ||
        InlineIsEqualGUID(interfaceId, APPLICATION_EVENTS_INTERFACE_ID))
    {
        *object = static_cast<IDispatch*>(this);
        AddRef();
        return S_OK;
    }

    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::AddRef()
{
    return ++referenceCount_;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::Release()
{
    ULONG remainingReferences = --referenceCount_;
    if (remainingReferences == 0)
    {
        delete this;
    }
    return remainingReferences;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::GetTypeInfoCount(UINT* typeInfoCount)
{
    if (typeInfoCount == nullptr)
    {
        return E_POINTER;
    }

    *typeInfoCount = 0;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::GetTypeInfo(
    UINT typeInfoIndex,
    LCID localeId,
    ITypeInfo** typeInfo)
{
    UNREFERENCED_PARAMETER(typeInfoIndex);
    UNREFERENCED_PARAMETER(localeId);
    if (typeInfo != nullptr)
    {
        *typeInfo = nullptr;
    }
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::GetIDsOfNames(
    REFIID interfaceId,
    LPOLESTR* names,
    UINT nameCount,
    LCID localeId,
    DISPID* dispatchIdentifiers)
{
    UNREFERENCED_PARAMETER(localeId);
    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (names == nullptr || dispatchIdentifiers == nullptr)
    {
        return E_POINTER;
    }
    if (nameCount != 1 || names[0] == nullptr || _wcsicmp(names[0], L"Quit") != 0)
    {
        return DISP_E_UNKNOWNNAME;
    }

    dispatchIdentifiers[0] = DISPATCH_ID_APPLICATION_QUIT;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::ApplicationEventSink::Invoke(
    DISPID dispatchIdentifier,
    REFIID interfaceId,
    LCID localeId,
    WORD flags,
    DISPPARAMS* parameters,
    VARIANT* resultValue,
    EXCEPINFO* exceptionInformation,
    UINT* argumentErrorIndex)
{
    UNREFERENCED_PARAMETER(localeId);
    UNREFERENCED_PARAMETER(flags);
    UNREFERENCED_PARAMETER(parameters);
    UNREFERENCED_PARAMETER(exceptionInformation);
    UNREFERENCED_PARAMETER(argumentErrorIndex);

    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (dispatchIdentifier != DISPATCH_ID_APPLICATION_QUIT)
    {
        return DISP_E_MEMBERNOTFOUND;
    }
    if (resultValue != nullptr)
    {
        VariantInit(resultValue);
    }

    owner_->MarkShuttingDown();
    return S_OK;
}

OutlookCloseToTrayAddIn::OutlookCloseToTrayAddIn() noexcept
    : windowHooks_(
          BeforeExplorerCloseCallback,
          AfterExplorerCloseCallback,
          DeferredReplacementCallback,
          ApplicationQuitCallback,
          this),
      trayMenuHook_(TrayQuitRequestCallback, this)
{
    ++s_liveComObjects;
}

OutlookCloseToTrayAddIn::~OutlookCloseToTrayAddIn() noexcept
{
    Disconnect();
    --s_liveComObjects;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::QueryInterface(REFIID interfaceId, void** object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }

    *object = nullptr;
    if (InlineIsEqualGUID(interfaceId, IID_IUnknown) ||
        InlineIsEqualGUID(interfaceId, IID_IDispatch) ||
        InlineIsEqualGUID(interfaceId, __uuidof(IDTExtensibility2)))
    {
        *object = static_cast<IDTExtensibility2*>(this);
        AddRef();
        return S_OK;
    }

    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::AddRef()
{
    return ++referenceCount_;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayAddIn::Release()
{
    ULONG remainingReferences = --referenceCount_;
    if (remainingReferences == 0)
    {
        delete this;
    }
    return remainingReferences;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::GetTypeInfoCount(UINT* typeInfoCount)
{
    if (typeInfoCount == nullptr)
    {
        return E_POINTER;
    }

    *typeInfoCount = 0;
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::GetTypeInfo(
    UINT typeInfoIndex,
    LCID localeId,
    ITypeInfo** typeInfo)
{
    UNREFERENCED_PARAMETER(typeInfoIndex);
    UNREFERENCED_PARAMETER(localeId);
    if (typeInfo != nullptr)
    {
        *typeInfo = nullptr;
    }
    return E_NOTIMPL;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::GetIDsOfNames(
    REFIID interfaceId,
    LPOLESTR* names,
    UINT nameCount,
    LCID localeId,
    DISPID* dispatchIdentifiers)
{
    UNREFERENCED_PARAMETER(localeId);
    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (names == nullptr || dispatchIdentifiers == nullptr)
    {
        return E_POINTER;
    }
    if (nameCount != 1 || names[0] == nullptr)
    {
        return DISP_E_UNKNOWNNAME;
    }

    struct DispatchName
    {
        const wchar_t* name;
        DISPID identifier;
    };

    constexpr DispatchName DISPATCH_NAMES[] = {
        {L"OnConnection", DISPATCH_ID_ON_CONNECTION},
        {L"OnDisconnection", DISPATCH_ID_ON_DISCONNECTION},
        {L"OnAddInsUpdate", DISPATCH_ID_ON_ADD_INS_UPDATE},
        {L"OnStartupComplete", DISPATCH_ID_ON_STARTUP_COMPLETE},
        {L"BeginShutdown", DISPATCH_ID_BEGIN_SHUTDOWN},
        {L"OnBeginShutdown", DISPATCH_ID_BEGIN_SHUTDOWN}};

    for (const DispatchName& dispatchName : DISPATCH_NAMES)
    {
        if (_wcsicmp(names[0], dispatchName.name) == 0)
        {
            dispatchIdentifiers[0] = dispatchName.identifier;
            return S_OK;
        }
    }

    return DISP_E_UNKNOWNNAME;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::Invoke(
    DISPID dispatchIdentifier,
    REFIID interfaceId,
    LCID localeId,
    WORD flags,
    DISPPARAMS* parameters,
    VARIANT* resultValue,
    EXCEPINFO* exceptionInformation,
    UINT* argumentErrorIndex)
{
    UNREFERENCED_PARAMETER(localeId);
    UNREFERENCED_PARAMETER(flags);
    UNREFERENCED_PARAMETER(exceptionInformation);
    UNREFERENCED_PARAMETER(argumentErrorIndex);

    if (!InlineIsEqualGUID(interfaceId, IID_NULL))
    {
        return DISP_E_UNKNOWNINTERFACE;
    }
    if (resultValue != nullptr)
    {
        VariantInit(resultValue);
    }

    SAFEARRAY* customArray = nullptr;
    SAFEARRAY** custom = &customArray;
    switch (dispatchIdentifier)
    {
    case DISPATCH_ID_ON_CONNECTION:
    {
        if (parameters == nullptr || parameters->cArgs < 4)
        {
            return DISP_E_BADPARAMCOUNT;
        }

        ComPtr<IDispatch> application;
        HRESULT result = CopyDispatchFromVariant(parameters->rgvarg[3], &application);
        if (FAILED(result))
        {
            return result;
        }

        LONG connectMode = 0;
        result = VariantToLong(parameters->rgvarg[2], &connectMode);
        if (FAILED(result))
        {
            return result;
        }

        ComPtr<IDispatch> addInInstance;
        CopyDispatchFromVariant(parameters->rgvarg[1], &addInInstance);
        return OnConnection(
            application.Get(),
            static_cast<ExtConnectMode>(connectMode),
            addInInstance.Get(),
            custom);
    }

    case DISPATCH_ID_ON_DISCONNECTION:
    {
        if (parameters == nullptr || parameters->cArgs < 2)
        {
            return DISP_E_BADPARAMCOUNT;
        }

        LONG removeMode = 0;
        HRESULT result = VariantToLong(parameters->rgvarg[1], &removeMode);
        if (FAILED(result))
        {
            return result;
        }
        return OnDisconnection(static_cast<ExtDisconnectMode>(removeMode), custom);
    }

    case DISPATCH_ID_ON_ADD_INS_UPDATE:
        return OnAddInsUpdate(custom);

    case DISPATCH_ID_ON_STARTUP_COMPLETE:
        return OnStartupComplete(custom);

    case DISPATCH_ID_BEGIN_SHUTDOWN:
        return BeginShutdown(custom);

    default:
        return DISP_E_MEMBERNOTFOUND;
    }
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::OnConnection(
    IDispatch* application,
    ExtConnectMode connectMode,
    IDispatch* addInInstance,
    SAFEARRAY** custom)
{
    UNREFERENCED_PARAMETER(connectMode);
    UNREFERENCED_PARAMETER(addInInstance);
    UNREFERENCED_PARAMETER(custom);

    Disconnect();
    if (application == nullptr)
    {
        return E_POINTER;
    }

    isShuttingDown_ = false;
    application_ = application;

    HRESULT result = ConnectApplicationEvents();
    if (FAILED(result))
    {
        Disconnect();
        return result;
    }

    result = ConnectToExplorers(application);
    if (FAILED(result))
    {
        Disconnect();
        return result;
    }

    result = ConnectExplorerEvents();
    if (FAILED(result))
    {
        Disconnect();
        return result;
    }

    result = AttachExistingExplorers();
    if (FAILED(result))
    {
        Disconnect();
        return result;
    }

    EnsureTrayMenuHook();
    return result;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::OnDisconnection(
    ExtDisconnectMode removeMode,
    SAFEARRAY** custom)
{
    UNREFERENCED_PARAMETER(removeMode);
    UNREFERENCED_PARAMETER(custom);
    MarkShuttingDown();
    Disconnect();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::OnAddInsUpdate(SAFEARRAY** custom)
{
    UNREFERENCED_PARAMETER(custom);
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::OnStartupComplete(SAFEARRAY** custom)
{
    UNREFERENCED_PARAMETER(custom);
    if (explorers_ == nullptr)
    {
        return S_OK;
    }

    HRESULT result = AttachExistingExplorers();
    if (FAILED(result))
    {
        return result;
    }

    EnsureTrayMenuHook();
    return S_OK;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayAddIn::BeginShutdown(SAFEARRAY** custom)
{
    UNREFERENCED_PARAMETER(custom);
    MarkShuttingDown();
    Disconnect();
    return S_OK;
}

HRESULT OutlookCloseToTrayAddIn::ConnectApplicationEvents()
{
    ComPtr<IConnectionPointContainer> connectionPointContainer;
    HRESULT result = application_.As(&connectionPointContainer);
    if (FAILED(result))
    {
        return result;
    }

    result = connectionPointContainer->FindConnectionPoint(
        APPLICATION_EVENTS_INTERFACE_ID,
        applicationConnectionPoint_.ReleaseAndGetAddressOf());
    if (FAILED(result))
    {
        return result;
    }

    ApplicationEventSink* eventSink = new (std::nothrow) ApplicationEventSink(this);
    if (eventSink == nullptr)
    {
        return E_OUTOFMEMORY;
    }
    applicationEventSink_.Attach(eventSink);

    return applicationConnectionPoint_->Advise(applicationEventSink_.Get(), &applicationEventCookie_);
}

HRESULT OutlookCloseToTrayAddIn::ConnectToExplorers(IDispatch* application)
{
    VARIANT explorersValue{};
    HRESULT result = GetDispatchProperty(application, L"Explorers", &explorersValue);
    if (FAILED(result))
    {
        return result;
    }

    result = CopyDispatchFromVariant(explorersValue, &explorers_);
    VariantClear(&explorersValue);
    return result;
}

HRESULT OutlookCloseToTrayAddIn::ConnectExplorerEvents()
{
    ComPtr<IConnectionPointContainer> connectionPointContainer;
    HRESULT result = explorers_.As(&connectionPointContainer);
    if (FAILED(result))
    {
        return result;
    }

    result = connectionPointContainer->FindConnectionPoint(
        EXPLORERS_EVENTS_INTERFACE_ID,
        explorersConnectionPoint_.ReleaseAndGetAddressOf());
    if (FAILED(result))
    {
        return result;
    }

    ExplorersEventSink* eventSink = new (std::nothrow) ExplorersEventSink(this);
    if (eventSink == nullptr)
    {
        return E_OUTOFMEMORY;
    }
    explorersEventSink_.Attach(eventSink);

    return explorersConnectionPoint_->Advise(explorersEventSink_.Get(), &explorersEventCookie_);
}

HRESULT OutlookCloseToTrayAddIn::AttachExistingExplorers()
{
    LONG explorerCount = 0;
    HRESULT result = GetExplorerCount(&explorerCount);
    if (FAILED(result))
    {
        return result;
    }

    for (LONG explorerIndex = 1; explorerIndex <= explorerCount; ++explorerIndex)
    {
        ComPtr<IDispatch> explorer;
        result = GetExplorerAt(explorerIndex, &explorer);
        if (FAILED(result))
        {
            return result;
        }

        result = AttachExplorer(explorer.Get());
        if (FAILED(result))
        {
            return result;
        }
    }

    return S_OK;
}

HRESULT OutlookCloseToTrayAddIn::AttachExplorer(IDispatch* explorer)
{
    HWND windowHandle = nullptr;
    HRESULT result = GetExplorerWindow(explorer, &windowHandle);
    if (FAILED(result))
    {
        return result;
    }

    result = windowHooks_.Attach(windowHandle);
    EnsureTrayMenuHook();
    return result;
}

HRESULT OutlookCloseToTrayAddIn::HandleNewExplorer(IDispatch* explorer)
{
    HRESULT result = AttachExplorer(explorer);
    if (FAILED(result))
    {
        return result;
    }

    if (pendingReplacementWindowHandle_ != nullptr ||
        pendingReopenWindowHandle_ != nullptr ||
        trayAnchorExplorer_ == nullptr ||
        trayAnchorFolder_ == nullptr ||
        trayAnchorWindowHandle_ == nullptr ||
        !hasTrayAnchorPlacement_ ||
        IsWindow(trayAnchorWindowHandle_) == FALSE ||
        IsWindowVisible(trayAnchorWindowHandle_) != FALSE ||
        IsIconic(trayAnchorWindowHandle_) == FALSE)
    {
        return result;
    }

    HWND newWindowHandle = nullptr;
    result = GetExplorerWindow(explorer, &newWindowHandle);
    if (FAILED(result) || newWindowHandle == trayAnchorWindowHandle_)
    {
        return result;
    }

    LONG explorerCount = 0;
    result = GetExplorerCount(&explorerCount);
    if (FAILED(result) || explorerCount < 2)
    {
        return result;
    }

    HRESULT operationResult = SetDispatchObjectProperty(
        explorer,
        L"CurrentFolder",
        trayAnchorFolder_.Get());
    if (FAILED(operationResult))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to prepare the reopened Explorer folder.\n");
    }

    operationResult = ApplyExplorerGeometry(explorer, trayAnchorGeometry_);
    if (FAILED(operationResult))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to prepare the reopened Explorer geometry.\n");
    }

    if (ShouldRestoreMaximized(trayAnchorWindowPlacement_))
    {
        operationResult = SetDispatchLongProperty(
            explorer,
            L"WindowState",
            OUTLOOK_WINDOW_STATE_MAXIMIZED);
        if (FAILED(operationResult))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to prepare the reopened Explorer maximized state.\n");
        }
    }

    pendingReopenExplorer_ = explorer;
    pendingReopenWindowHandle_ = newWindowHandle;
    result = windowHooks_.ScheduleDeferredCallback(
        newWindowHandle,
        REOPEN_SETTLE_DELAY_MILLISECONDS);
    if (FAILED(result))
    {
        ClearPendingReopen();
    }
    return result;
}

HRESULT OutlookCloseToTrayAddIn::GetExplorerCount(LONG* explorerCount)
{
    if (explorerCount == nullptr)
    {
        return E_POINTER;
    }

    VARIANT countValue{};
    HRESULT result = GetDispatchProperty(explorers_.Get(), L"Count", &countValue);
    if (FAILED(result))
    {
        return result;
    }

    result = VariantToLong(countValue, explorerCount);
    VariantClear(&countValue);
    return result;
}

HRESULT OutlookCloseToTrayAddIn::GetExplorerAt(LONG explorerIndex, ComPtr<IDispatch>* explorer)
{
    if (explorer == nullptr)
    {
        return E_POINTER;
    }

    VARIANT explorerValue{};
    HRESULT result = GetDispatchPropertyWithLongArgument(
        explorers_.Get(),
        L"Item",
        explorerIndex,
        &explorerValue);
    if (FAILED(result))
    {
        return result;
    }

    result = CopyDispatchFromVariant(explorerValue, explorer);
    VariantClear(&explorerValue);
    return result;
}

HRESULT OutlookCloseToTrayAddIn::GetExplorerWindow(IDispatch* explorer, HWND* windowHandle)
{
    if (explorer == nullptr || windowHandle == nullptr)
    {
        return E_POINTER;
    }

    ComPtr<IOleWindow> oleWindow;
    HRESULT result = explorer->QueryInterface(IID_PPV_ARGS(oleWindow.ReleaseAndGetAddressOf()));
    if (FAILED(result))
    {
        return result;
    }

    *windowHandle = nullptr;
    result = oleWindow->GetWindow(windowHandle);
    if (FAILED(result))
    {
        return result;
    }

    return *windowHandle == nullptr ? E_FAIL : S_OK;
}

HRESULT OutlookCloseToTrayAddIn::FindExplorerByWindow(
    HWND windowHandle,
    ComPtr<IDispatch>* matchingExplorer)
{
    if (matchingExplorer == nullptr)
    {
        return E_POINTER;
    }

    matchingExplorer->Reset();
    LONG explorerCount = 0;
    HRESULT result = GetExplorerCount(&explorerCount);
    if (FAILED(result))
    {
        return result;
    }

    for (LONG explorerIndex = 1; explorerIndex <= explorerCount; ++explorerIndex)
    {
        ComPtr<IDispatch> explorer;
        result = GetExplorerAt(explorerIndex, &explorer);
        if (FAILED(result))
        {
            return result;
        }

        HWND explorerWindowHandle = nullptr;
        result = GetExplorerWindow(explorer.Get(), &explorerWindowHandle);
        if (FAILED(result))
        {
            continue;
        }

        if (explorerWindowHandle == windowHandle)
        {
            *matchingExplorer = explorer;
            return S_OK;
        }
    }

    return HRESULT_FROM_WIN32(ERROR_NOT_FOUND);
}

HRESULT OutlookCloseToTrayAddIn::GetDefaultFolder(LONG folderType, ComPtr<IDispatch>* folder)
{
    if (folder == nullptr)
    {
        return E_POINTER;
    }

    VARIANT sessionValue{};
    HRESULT result = GetDispatchProperty(application_.Get(), L"Session", &sessionValue);
    if (FAILED(result))
    {
        return result;
    }

    ComPtr<IDispatch> session;
    result = CopyDispatchFromVariant(sessionValue, &session);
    VariantClear(&sessionValue);
    if (FAILED(result))
    {
        return result;
    }

    VARIANTARG folderTypeArgument{};
    folderTypeArgument.vt = VT_I4;
    folderTypeArgument.lVal = folderType;

    VARIANT folderValue{};
    result = InvokeDispatchMethod(
        session.Get(),
        L"GetDefaultFolder",
        &folderTypeArgument,
        1,
        &folderValue);
    if (FAILED(result))
    {
        return result;
    }

    result = CopyDispatchFromVariant(folderValue, folder);
    VariantClear(&folderValue);
    return result;
}

HRESULT OutlookCloseToTrayAddIn::CreateExplorerForFolder(
    IDispatch* folder,
    ComPtr<IDispatch>* explorer)
{
    if (folder == nullptr || explorer == nullptr)
    {
        return E_POINTER;
    }

    VARIANTARG addArguments[2]{};
    addArguments[0].vt = VT_I4;
    addArguments[0].lVal = OUTLOOK_FOLDER_DISPLAY_NORMAL;
    addArguments[1].vt = VT_DISPATCH;
    addArguments[1].pdispVal = folder;

    VARIANT explorerValue{};
    HRESULT result = InvokeDispatchMethod(explorers_.Get(), L"Add", addArguments, 2, &explorerValue);
    if (FAILED(result))
    {
        return result;
    }

    result = CopyDispatchFromVariant(explorerValue, explorer);
    VariantClear(&explorerValue);
    return result;
}

HRESULT OutlookCloseToTrayAddIn::CreateMinimizedReplacement(HWND closingWindowHandle)
{
    LONG explorerCount = 0;
    HRESULT result = GetExplorerCount(&explorerCount);
    if (FAILED(result) || explorerCount != 1)
    {
        return result;
    }

    WINDOWPLACEMENT closingWindowPlacement{};
    result = CaptureWindowPlacement(closingWindowHandle, &closingWindowPlacement);
    if (FAILED(result))
    {
        return result;
    }

    ComPtr<IDispatch> closingExplorer;
    result = FindExplorerByWindow(closingWindowHandle, &closingExplorer);
    if (FAILED(result))
    {
        return result;
    }

    ExplorerGeometry closingGeometry{};
    result = CaptureExplorerGeometry(closingExplorer.Get(), &closingGeometry);
    if (FAILED(result))
    {
        return result;
    }

    if (closingWindowHandle == trayAnchorWindowHandle_)
    {
        ClearTrayAnchor();
    }
    ClearPendingReopen();

    VARIANT folderValue{};
    result = GetDispatchProperty(closingExplorer.Get(), L"CurrentFolder", &folderValue);
    if (FAILED(result))
    {
        return result;
    }

    ComPtr<IDispatch> currentFolder;
    result = CopyDispatchFromVariant(folderValue, &currentFolder);
    VariantClear(&folderValue);
    if (FAILED(result))
    {
        return result;
    }

    ComPtr<IDispatch> alternateFolder;
    result = GetDefaultFolder(OUTLOOK_DEFAULT_FOLDER_CALENDAR, &alternateFolder);
    if (FAILED(result))
    {
        return result;
    }

    ComPtr<IDispatch> replacementExplorer;
    result = CreateExplorerForFolder(alternateFolder.Get(), &replacementExplorer);
    if (FAILED(result))
    {
        return result;
    }

    result = GetExplorerCount(&explorerCount);
    if (FAILED(result))
    {
        return result;
    }

    if (explorerCount == 1)
    {
        replacementExplorer.Reset();
        alternateFolder.Reset();

        result = GetDefaultFolder(OUTLOOK_DEFAULT_FOLDER_INBOX, &alternateFolder);
        if (FAILED(result))
        {
            return result;
        }

        result = CreateExplorerForFolder(alternateFolder.Get(), &replacementExplorer);
        if (FAILED(result))
        {
            return result;
        }

        result = GetExplorerCount(&explorerCount);
        if (FAILED(result))
        {
            return result;
        }
    }

    if (explorerCount < 2)
    {
        return E_FAIL;
    }

    result = ApplyExplorerGeometry(replacementExplorer.Get(), closingGeometry);
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to prepare the replacement Explorer geometry.\n");
    }

    HWND replacementWindowHandle = nullptr;
    result = GetExplorerWindow(replacementExplorer.Get(), &replacementWindowHandle);
    if (FAILED(result))
    {
        return result;
    }

    result = AttachExplorer(replacementExplorer.Get());
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to attach the replacement Explorer window.\n");
    }

    result = windowHooks_.SetVisibilitySuppressed(replacementWindowHandle, true);
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to suppress replacement Explorer visibility.\n");
    }

    result = InvokeDispatchMethod(replacementExplorer.Get(), L"Display", nullptr, 0, nullptr);
    if (FAILED(result))
    {
        windowHooks_.SetVisibilitySuppressed(replacementWindowHandle, false);
        return result;
    }

    pendingReplacementExplorer_ = replacementExplorer;
    pendingReplacementFolder_ = currentFolder;
    pendingClosingWindowHandle_ = closingWindowHandle;
    pendingReplacementWindowHandle_ = replacementWindowHandle;
    pendingReplacementWindowPlacement_ = closingWindowPlacement;
    pendingReplacementGeometry_ = closingGeometry;
    hasPendingReplacementWindowPlacement_ = true;

    SetDispatchLongProperty(
        replacementExplorer.Get(),
        L"WindowState",
        OUTLOOK_WINDOW_STATE_MINIMIZED);
    SendMessageW(replacementWindowHandle, WM_SYSCOMMAND, SC_MINIMIZE, 0);
    if (ShouldRestoreMaximized(closingWindowPlacement))
    {
        result = ApplyMinimizedWindowPlacement(
            replacementWindowHandle,
            closingWindowPlacement);
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to apply the initial maximized placement.\n");
        }
    }
    ShowWindow(replacementWindowHandle, SW_HIDE);

    result = windowHooks_.ScheduleDeferredCallback(
        replacementWindowHandle,
        REPLACEMENT_SETTLE_DELAY_MILLISECONDS);
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to schedule initial replacement Explorer finalization.\n");
        windowHooks_.SetVisibilitySuppressed(replacementWindowHandle, false);
    }
    return S_OK;
}

HRESULT OutlookCloseToTrayAddIn::EnsureTrayMenuHook() noexcept
{
    HRESULT result = trayMenuHook_.Attach(GetCurrentProcessId());
    if (FAILED(result) && result != HRESULT_FROM_WIN32(ERROR_NOT_FOUND))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to hook Outlook's notification-area menu.\n");
    }
    return result;
}

void OutlookCloseToTrayAddIn::BeforeExplorerCloseCallback(
    HWND windowHandle,
    void* callbackData) noexcept
{
    OutlookCloseToTrayAddIn* addIn = static_cast<OutlookCloseToTrayAddIn*>(callbackData);
    if (addIn != nullptr)
    {
        addIn->BeforeExplorerClose(windowHandle);
    }
}

void OutlookCloseToTrayAddIn::DeferredReplacementCallback(
    HWND windowHandle,
    void* callbackData) noexcept
{
    OutlookCloseToTrayAddIn* addIn = static_cast<OutlookCloseToTrayAddIn*>(callbackData);
    if (addIn != nullptr)
    {
        addIn->FinishDeferredWindow(windowHandle);
    }
}

void OutlookCloseToTrayAddIn::AfterExplorerCloseCallback(
    HWND windowHandle,
    void* callbackData) noexcept
{
    OutlookCloseToTrayAddIn* addIn = static_cast<OutlookCloseToTrayAddIn*>(callbackData);
    if (addIn != nullptr)
    {
        addIn->AfterExplorerClose(windowHandle);
    }
}

void OutlookCloseToTrayAddIn::ApplicationQuitCallback(
    HWND windowHandle,
    void* callbackData) noexcept
{
    UNREFERENCED_PARAMETER(windowHandle);

    OutlookCloseToTrayAddIn* addIn = static_cast<OutlookCloseToTrayAddIn*>(callbackData);
    if (addIn != nullptr)
    {
        addIn->QuitApplication();
    }
}

void OutlookCloseToTrayAddIn::TrayQuitRequestCallback(void* callbackData) noexcept
{
    OutlookCloseToTrayAddIn* addIn = static_cast<OutlookCloseToTrayAddIn*>(callbackData);
    if (addIn != nullptr)
    {
        addIn->RequestApplicationQuitFromTray();
    }
}

void OutlookCloseToTrayAddIn::BeforeExplorerClose(HWND windowHandle) noexcept
{
    if (isShuttingDown_)
    {
        return;
    }

    try
    {
        EnsureTrayMenuHook();
        HRESULT result = CreateMinimizedReplacement(windowHandle);
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to create a replacement Explorer window.\n");
        }
    }
    catch (...)
    {
        OutputDebugStringW(L"OutlookCloseToTray: Unexpected failure while preparing to close an Explorer window.\n");
    }
}

void OutlookCloseToTrayAddIn::AfterExplorerClose(HWND windowHandle) noexcept
{
    if (windowHandle != pendingClosingWindowHandle_)
    {
        return;
    }

    pendingClosingWindowHandle_ = nullptr;
}

void OutlookCloseToTrayAddIn::FinishDeferredWindow(HWND windowHandle) noexcept
{
    if (windowHandle == pendingReplacementWindowHandle_)
    {
        FinishReplacement(windowHandle);
        return;
    }

    if (windowHandle == pendingReopenWindowHandle_)
    {
        FinishReopen(windowHandle);
    }
}

void OutlookCloseToTrayAddIn::FinishReplacement(HWND windowHandle) noexcept
{
    if (windowHandle != pendingReplacementWindowHandle_)
    {
        return;
    }

    ComPtr<IDispatch> replacementExplorer = pendingReplacementExplorer_;
    ComPtr<IDispatch> replacementFolder = pendingReplacementFolder_;
    WINDOWPLACEMENT replacementWindowPlacement = pendingReplacementWindowPlacement_;
    ExplorerGeometry replacementGeometry = pendingReplacementGeometry_;
    bool hasReplacementWindowPlacement = hasPendingReplacementWindowPlacement_;
    pendingReplacementExplorer_.Reset();
    pendingReplacementFolder_.Reset();
    pendingClosingWindowHandle_ = nullptr;
    pendingReplacementWindowHandle_ = nullptr;
    pendingReplacementWindowPlacement_ = {};
    pendingReplacementGeometry_ = {};
    hasPendingReplacementWindowPlacement_ = false;

    if (isShuttingDown_ ||
        replacementExplorer == nullptr ||
        replacementFolder == nullptr ||
        !hasReplacementWindowPlacement)
    {
        windowHooks_.SetVisibilitySuppressed(windowHandle, false);
        return;
    }

    try
    {
        // Outlook resets CurrentFolder while Display is creating the replacement
        HRESULT result = SetDispatchObjectProperty(
            replacementExplorer.Get(),
            L"CurrentFolder",
            replacementFolder.Get());
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to restore the replacement Explorer folder.\n");
            windowHooks_.SetVisibilitySuppressed(windowHandle, false);
            return;
        }

        result = AttachExplorer(replacementExplorer.Get());
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to attach the settled replacement Explorer window.\n");
        }

        result = SetDispatchLongProperty(
            replacementExplorer.Get(),
            L"WindowState",
            OUTLOOK_WINDOW_STATE_MINIMIZED);
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to minimize the replacement Explorer through Outlook.\n");
        }

        SendMessageW(windowHandle, WM_SYSCOMMAND, SC_MINIMIZE, 0);
        if (ShouldRestoreMaximized(replacementWindowPlacement))
        {
            result = ApplyMinimizedWindowPlacement(
                windowHandle,
                replacementWindowPlacement);
            if (FAILED(result))
            {
                OutputDebugStringW(L"OutlookCloseToTray: Failed to preserve the maximized replacement placement.\n");
            }
        }
        ShowWindow(windowHandle, SW_HIDE);
        windowHooks_.SetVisibilitySuppressed(windowHandle, false);

        ClearTrayAnchor();
        trayAnchorExplorer_ = replacementExplorer;
        trayAnchorFolder_ = replacementFolder;
        trayAnchorWindowHandle_ = windowHandle;
        trayAnchorWindowPlacement_ = replacementWindowPlacement;
        trayAnchorGeometry_ = replacementGeometry;
        hasTrayAnchorPlacement_ = true;
    }
    catch (...)
    {
        windowHooks_.SetVisibilitySuppressed(windowHandle, false);
        OutputDebugStringW(L"OutlookCloseToTray: Unexpected failure after closing an Explorer window.\n");
    }
}

void OutlookCloseToTrayAddIn::FinishReopen(HWND windowHandle) noexcept
{
    if (windowHandle != pendingReopenWindowHandle_)
    {
        return;
    }

    ComPtr<IDispatch> reopenedExplorer = pendingReopenExplorer_;
    ComPtr<IDispatch> anchorExplorer = trayAnchorExplorer_;
    HWND anchorWindowHandle = trayAnchorWindowHandle_;
    bool hasAnchorPlacement = hasTrayAnchorPlacement_;
    ClearPendingReopen();

    if (isShuttingDown_ ||
        reopenedExplorer == nullptr ||
        anchorExplorer == nullptr ||
        anchorWindowHandle == nullptr ||
        !hasAnchorPlacement ||
        IsWindow(windowHandle) == FALSE)
    {
        return;
    }

    try
    {
        HRESULT result = AttachExplorer(reopenedExplorer.Get());
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to attach the reopened Explorer window.\n");
        }

        result = InvokeDispatchMethod(anchorExplorer.Get(), L"Close", nullptr, 0, nullptr);
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to close the hidden tray anchor Explorer.\n");
        }
        else
        {
            ClearTrayAnchor();
        }

        result = InvokeDispatchMethod(reopenedExplorer.Get(), L"Activate", nullptr, 0, nullptr);
        if (FAILED(result))
        {
            OutputDebugStringW(L"OutlookCloseToTray: Failed to activate the reopened Explorer.\n");
        }
    }
    catch (...)
    {
        OutputDebugStringW(L"OutlookCloseToTray: Unexpected failure while reopening an Explorer window.\n");
    }
}

void OutlookCloseToTrayAddIn::ClearTrayAnchor() noexcept
{
    trayAnchorExplorer_.Reset();
    trayAnchorFolder_.Reset();
    trayAnchorWindowHandle_ = nullptr;
    trayAnchorWindowPlacement_ = {};
    trayAnchorGeometry_ = {};
    hasTrayAnchorPlacement_ = false;
}

void OutlookCloseToTrayAddIn::ClearPendingReopen() noexcept
{
    pendingReopenExplorer_.Reset();
    pendingReopenWindowHandle_ = nullptr;
}

void OutlookCloseToTrayAddIn::RequestApplicationQuitFromTray() noexcept
{
    HRESULT result = windowHooks_.RequestApplicationQuit();
    if (FAILED(result))
    {
        OutputDebugStringW(L"OutlookCloseToTray: Failed to dispatch the Close Outlook command.\n");
    }
}

void OutlookCloseToTrayAddIn::QuitApplication() noexcept
{
    if (isShuttingDown_ || application_ == nullptr)
    {
        return;
    }

    isShuttingDown_ = true;
    HRESULT result = InvokeDispatchMethod(application_.Get(), L"Quit", nullptr, 0, nullptr);
    if (FAILED(result))
    {
        isShuttingDown_ = false;
        OutputDebugStringW(L"OutlookCloseToTray: Application.Quit failed.\n");
    }
}

void OutlookCloseToTrayAddIn::MarkShuttingDown() noexcept
{
    isShuttingDown_ = true;
}

void OutlookCloseToTrayAddIn::Disconnect() noexcept
{
    isShuttingDown_ = true;
    trayMenuHook_.Detach();

    if (applicationConnectionPoint_ != nullptr && applicationEventCookie_ != 0)
    {
        applicationConnectionPoint_->Unadvise(applicationEventCookie_);
    }
    if (explorersConnectionPoint_ != nullptr && explorersEventCookie_ != 0)
    {
        explorersConnectionPoint_->Unadvise(explorersEventCookie_);
    }

    applicationEventCookie_ = 0;
    applicationConnectionPoint_.Reset();
    applicationEventSink_.Reset();
    explorersEventCookie_ = 0;
    explorersConnectionPoint_.Reset();
    explorersEventSink_.Reset();
    windowHooks_.DetachAll();
    pendingReplacementExplorer_.Reset();
    pendingReplacementFolder_.Reset();
    pendingClosingWindowHandle_ = nullptr;
    pendingReplacementWindowHandle_ = nullptr;
    pendingReplacementWindowPlacement_ = {};
    pendingReplacementGeometry_ = {};
    hasPendingReplacementWindowPlacement_ = false;
    ClearPendingReopen();
    ClearTrayAnchor();
    explorers_.Reset();
    application_.Reset();
}

class OutlookCloseToTrayClassFactory final : public IClassFactory
{
public:
    OutlookCloseToTrayClassFactory() noexcept;
    OutlookCloseToTrayClassFactory(const OutlookCloseToTrayClassFactory&) = delete;
    OutlookCloseToTrayClassFactory& operator=(const OutlookCloseToTrayClassFactory&) = delete;
    ~OutlookCloseToTrayClassFactory() noexcept;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID interfaceId, void** object) override;
    ULONG STDMETHODCALLTYPE AddRef() override;
    ULONG STDMETHODCALLTYPE Release() override;
    HRESULT STDMETHODCALLTYPE CreateInstance(IUnknown* outerObject, REFIID interfaceId, void** object) override;
    HRESULT STDMETHODCALLTYPE LockServer(BOOL lock) override;

private:
    std::atomic<ULONG> referenceCount_{1};
};

OutlookCloseToTrayClassFactory::OutlookCloseToTrayClassFactory() noexcept
{
    ++s_liveComObjects;
}

OutlookCloseToTrayClassFactory::~OutlookCloseToTrayClassFactory() noexcept
{
    --s_liveComObjects;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayClassFactory::QueryInterface(REFIID interfaceId, void** object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }

    *object = nullptr;
    if (InlineIsEqualGUID(interfaceId, IID_IUnknown) || InlineIsEqualGUID(interfaceId, IID_IClassFactory))
    {
        *object = static_cast<IClassFactory*>(this);
        AddRef();
        return S_OK;
    }

    return E_NOINTERFACE;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayClassFactory::AddRef()
{
    return ++referenceCount_;
}

ULONG STDMETHODCALLTYPE OutlookCloseToTrayClassFactory::Release()
{
    ULONG remainingReferences = --referenceCount_;
    if (remainingReferences == 0)
    {
        delete this;
    }
    return remainingReferences;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayClassFactory::CreateInstance(
    IUnknown* outerObject,
    REFIID interfaceId,
    void** object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }
    *object = nullptr;

    if (outerObject != nullptr)
    {
        return CLASS_E_NOAGGREGATION;
    }

    OutlookCloseToTrayAddIn* addIn = new (std::nothrow) OutlookCloseToTrayAddIn();
    if (addIn == nullptr)
    {
        return E_OUTOFMEMORY;
    }

    HRESULT result = addIn->QueryInterface(interfaceId, object);
    addIn->Release();
    return result;
}

HRESULT STDMETHODCALLTYPE OutlookCloseToTrayClassFactory::LockServer(BOOL lock)
{
    if (lock != FALSE)
    {
        ++s_serverLocks;
    }
    else
    {
        --s_serverLocks;
    }
    return S_OK;
}
}
}

BOOL WINAPI DllMain(HINSTANCE moduleInstance, DWORD reason, void* reserved)
{
    UNREFERENCED_PARAMETER(reserved);
    if (reason == DLL_PROCESS_ATTACH)
    {
        DisableThreadLibraryCalls(moduleInstance);
    }
    return TRUE;
}

STDAPI DllCanUnloadNow(void)
{
    return OutlookCloseToTray::s_liveComObjects.load() == 0 &&
            OutlookCloseToTray::s_serverLocks.load() == 0
        ? S_OK
        : S_FALSE;
}

STDAPI DllGetClassObject(
    REFCLSID classId,
    REFIID interfaceId,
    LPVOID* object)
{
    if (object == nullptr)
    {
        return E_POINTER;
    }
    *object = nullptr;

    if (!InlineIsEqualGUID(classId, OutlookCloseToTray::OUTLOOK_CLOSE_TO_TRAY_CLASS_ID))
    {
        return CLASS_E_CLASSNOTAVAILABLE;
    }

    OutlookCloseToTray::OutlookCloseToTrayClassFactory* classFactory =
        new (std::nothrow) OutlookCloseToTray::OutlookCloseToTrayClassFactory();
    if (classFactory == nullptr)
    {
        return E_OUTOFMEMORY;
    }

    HRESULT result = classFactory->QueryInterface(interfaceId, object);
    classFactory->Release();
    return result;
}
