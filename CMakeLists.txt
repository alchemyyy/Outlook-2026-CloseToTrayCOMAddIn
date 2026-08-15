cmake_minimum_required(VERSION 3.25)

project(OutlookCloseToTray LANGUAGES CXX)

if(NOT MSVC)
    message(FATAL_ERROR "OutlookCloseToTray requires MSVC")
endif()

add_library(OutlookCloseToTray SHARED
    src/AddInInterfaces.h
    src/ExplorerWindowHooks.cpp
    src/ExplorerWindowHooks.h
    src/OutlookCloseToTray.cpp
    src/OutlookCloseToTray.def
    src/TrayMenuHook.cpp
    src/TrayMenuHook.h
    src/WindowPlacement.cpp
    src/WindowPlacement.h
)

target_compile_features(OutlookCloseToTray PRIVATE cxx_std_20)
target_compile_definitions(OutlookCloseToTray PRIVATE
    NOMINMAX
    UNICODE
    WIN32_LEAN_AND_MEAN
    _UNICODE
)
target_compile_options(OutlookCloseToTray PRIVATE
    /EHsc
    /permissive-
    /utf-8
    /W4
    /WX
)
target_link_libraries(OutlookCloseToTray PRIVATE
    comctl32
    ole32
    oleaut32
)
set_property(
    TARGET OutlookCloseToTray
    PROPERTY MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>"
)

add_executable(OutlookCloseToTrayTests
    src/ExplorerWindowHooks.cpp
    src/ExplorerWindowHooks.h
    tests/ExplorerWindowHooksTests.cpp
)

target_compile_features(OutlookCloseToTrayTests PRIVATE cxx_std_20)
target_compile_definitions(OutlookCloseToTrayTests PRIVATE
    NOMINMAX
    UNICODE
    WIN32_LEAN_AND_MEAN
    _UNICODE
)
target_compile_options(OutlookCloseToTrayTests PRIVATE
    /EHsc
    /permissive-
    /utf-8
    /W4
    /WX
)
target_include_directories(OutlookCloseToTrayTests PRIVATE src)
target_link_libraries(OutlookCloseToTrayTests PRIVATE comctl32)
set_property(
    TARGET OutlookCloseToTrayTests
    PROPERTY MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>"
)

add_executable(OutlookCloseToTrayTrayMenuTests
    src/TrayMenuHook.cpp
    src/TrayMenuHook.h
    tests/TrayMenuHookTests.cpp
)

target_compile_features(OutlookCloseToTrayTrayMenuTests PRIVATE cxx_std_20)
target_compile_definitions(OutlookCloseToTrayTrayMenuTests PRIVATE
    NOMINMAX
    UNICODE
    WIN32_LEAN_AND_MEAN
    _UNICODE
)
target_compile_options(OutlookCloseToTrayTrayMenuTests PRIVATE
    /EHsc
    /permissive-
    /utf-8
    /W4
    /WX
)
target_include_directories(OutlookCloseToTrayTrayMenuTests PRIVATE src)
target_link_libraries(OutlookCloseToTrayTrayMenuTests PRIVATE comctl32 delayimp user32)
target_link_options(OutlookCloseToTrayTrayMenuTests PRIVATE /DELAYLOAD:user32.dll)
set_property(
    TARGET OutlookCloseToTrayTrayMenuTests
    PROPERTY MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>"
)

add_executable(OutlookCloseToTrayComTests
    src/AddInInterfaces.h
    tests/ComServerTests.cpp
)

target_compile_features(OutlookCloseToTrayComTests PRIVATE cxx_std_20)
target_compile_definitions(OutlookCloseToTrayComTests PRIVATE
    NOMINMAX
    UNICODE
    WIN32_LEAN_AND_MEAN
    _UNICODE
)
target_compile_options(OutlookCloseToTrayComTests PRIVATE
    /EHsc
    /permissive-
    /utf-8
    /W4
    /WX
)
target_include_directories(OutlookCloseToTrayComTests PRIVATE src)
set_property(
    TARGET OutlookCloseToTrayComTests
    PROPERTY MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>"
)

add_executable(OutlookCloseToTrayWindowPlacementTests
    src/WindowPlacement.cpp
    src/WindowPlacement.h
    tests/WindowPlacementTests.cpp
)

target_compile_features(OutlookCloseToTrayWindowPlacementTests PRIVATE cxx_std_20)
target_compile_definitions(OutlookCloseToTrayWindowPlacementTests PRIVATE
    NOMINMAX
    UNICODE
    WIN32_LEAN_AND_MEAN
    _UNICODE
)
target_compile_options(OutlookCloseToTrayWindowPlacementTests PRIVATE
    /EHsc
    /permissive-
    /utf-8
    /W4
    /WX
)
target_include_directories(OutlookCloseToTrayWindowPlacementTests PRIVATE src)
target_link_libraries(OutlookCloseToTrayWindowPlacementTests PRIVATE user32)
set_property(
    TARGET OutlookCloseToTrayWindowPlacementTests
    PROPERTY MSVC_RUNTIME_LIBRARY "MultiThreaded$<$<CONFIG:Debug>:Debug>"
)

enable_testing()
add_test(NAME ExplorerWindowHooks COMMAND OutlookCloseToTrayTests)
add_test(NAME TrayMenuHook COMMAND OutlookCloseToTrayTrayMenuTests)
add_test(
    NAME ComServer
    COMMAND OutlookCloseToTrayComTests $<TARGET_FILE:OutlookCloseToTray>
)
add_test(NAME WindowPlacement COMMAND OutlookCloseToTrayWindowPlacementTests)
