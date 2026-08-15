#pragma once

#include <oaidl.h>

namespace OutlookCloseToTray
{
enum ExtConnectMode
{
    EXT_CONNECT_MODE_AFTER_STARTUP = 0,
    EXT_CONNECT_MODE_STARTUP = 1,
    EXT_CONNECT_MODE_EXTERNAL = 2,
    EXT_CONNECT_MODE_COMMAND_LINE = 3
};

enum ExtDisconnectMode
{
    EXT_DISCONNECT_MODE_HOST_SHUTDOWN = 0,
    EXT_DISCONNECT_MODE_USER_CLOSED = 1
};

// Microsoft Add-in Designer IDTExtensibility2
MIDL_INTERFACE("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")
IDTExtensibility2 : public IDispatch
{
public:
    virtual HRESULT STDMETHODCALLTYPE OnConnection(
        IDispatch* application,
        ExtConnectMode connectMode,
        IDispatch* addInInstance,
        SAFEARRAY** custom) = 0;

    virtual HRESULT STDMETHODCALLTYPE OnDisconnection(
        ExtDisconnectMode removeMode,
        SAFEARRAY** custom) = 0;

    virtual HRESULT STDMETHODCALLTYPE OnAddInsUpdate(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE OnStartupComplete(SAFEARRAY** custom) = 0;
    virtual HRESULT STDMETHODCALLTYPE BeginShutdown(SAFEARRAY** custom) = 0;
};
}
