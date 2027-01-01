cmake_minimum_required(VERSION 3.25)
project(jp_cel VERSION 0.3.0 LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)
set(CMAKE_EXPORT_COMPILE_COMMANDS ON)

set(HAJIMU_INCLUDE_DIR "" CACHE PATH "はじむ include path")
if(NOT HAJIMU_INCLUDE_DIR)
    if(EXISTS "${CMAKE_SOURCE_DIR}/../../jp/include")
        set(HAJIMU_INCLUDE_DIR "${CMAKE_SOURCE_DIR}/../../jp/include")
    elseif(EXISTS "/usr/local/include/hajimu")
        set(HAJIMU_INCLUDE_DIR "/usr/local/include/hajimu")
    else()
        set(HAJIMU_INCLUDE_DIR "${CMAKE_SOURCE_DIR}/include")
    endif()
endif()

find_package(ZLIB REQUIRED)

add_library(jp_cel_core STATIC
    src/cel.cpp
)

set_target_properties(jp_cel_core PROPERTIES
    POSITION_INDEPENDENT_CODE ON
)

target_include_directories(jp_cel_core PUBLIC
    ${CMAKE_SOURCE_DIR}/include
)

if(MSVC)
    target_compile_options(jp_cel_core PRIVATE /W4 /permissive-)
else()
    target_compile_options(jp_cel_core PRIVATE -Wall -Wextra -Wpedantic)
endif()

target_link_libraries(jp_cel_core PUBLIC ZLIB::ZLIB)

add_library(jp_cel SHARED
    src/plugin.cpp
)

target_include_directories(jp_cel PRIVATE
    ${CMAKE_SOURCE_DIR}/include
    ${HAJIMU_INCLUDE_DIR}
)

target_link_libraries(jp_cel PRIVATE jp_cel_core)

if(MSVC)
    target_compile_options(jp_cel PRIVATE /W4 /permissive-)
else()
    target_compile_options(jp_cel PRIVATE
        -Wall -Wextra -Wpedantic
        $<$<CXX_COMPILER_ID:AppleClang>:-Wno-nested-anon-types>
        $<$<CXX_COMPILER_ID:Clang>:-Wno-nested-anon-types>
        $<$<PLATFORM_ID:Darwin>:-fPIC>
        $<$<PLATFORM_ID:Linux>:-fPIC>
    )
endif()

set_target_properties(jp_cel PROPERTIES
    PREFIX ""
    SUFFIX ".hjp"
    OUTPUT_NAME "jp_cel"
)

option(BUILD_TESTS "テストをビルドする" OFF)
if(BUILD_TESTS)
    enable_testing()
    add_executable(test_jp_cel tests/test_jp_cel.cpp)
    target_include_directories(test_jp_cel PRIVATE ${CMAKE_SOURCE_DIR}/include)
    target_link_libraries(test_jp_cel PRIVATE jp_cel_core)
    add_test(NAME test_jp_cel COMMAND test_jp_cel)

    set(HAJIMU_EXECUTABLE "${CMAKE_SOURCE_DIR}/../../jp/nihongo" CACHE FILEPATH "はじむ実行ファイル")
    if(EXISTS "${HAJIMU_EXECUTABLE}")
        add_test(NAME test_hajimu_integration COMMAND "${HAJIMU_EXECUTABLE}" "${CMAKE_SOURCE_DIR}/tests/integration.jp")
        set_tests_properties(test_hajimu_integration PROPERTIES WORKING_DIRECTORY "${CMAKE_SOURCE_DIR}")
        find_package(Python3 COMPONENTS Interpreter)
        if(Python3_Interpreter_FOUND)
            add_test(NAME test_guarded_edit COMMAND "${Python3_EXECUTABLE}" "${CMAKE_SOURCE_DIR}/tests/guarded_edit.py" "${HAJIMU_EXECUTABLE}" "$<TARGET_FILE:jp_cel>")
            add_test(NAME test_exchange_precision COMMAND "${Python3_EXECUTABLE}" "${CMAKE_SOURCE_DIR}/tests/exchange_precision.py" "${HAJIMU_EXECUTABLE}" "$<TARGET_FILE:jp_cel>")
        endif()
    endif()
endif()
