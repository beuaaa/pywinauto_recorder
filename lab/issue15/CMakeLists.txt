cmake_minimum_required(VERSION 3.10)
project(qt_sample LANGUAGES CXX)
set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_AUTOMOC ON)
find_package(Qt${QT_MAJOR_VERSION} COMPONENTS Core Gui Widgets Quick REQUIRED)
add_executable(qt_sample qt_sample.cpp)
target_link_libraries(qt_sample PRIVATE Qt${QT_MAJOR_VERSION}::Core Qt${QT_MAJOR_VERSION}::Gui
                      Qt${QT_MAJOR_VERSION}::Widgets Qt${QT_MAJOR_VERSION}::Quick)
# The same application without Qt Quick: the server must not need Qt Quick there.
add_executable(qt_sample_widgets qt_sample.cpp)
target_compile_definitions(qt_sample_widgets PRIVATE WITHOUT_QUICK)
target_link_libraries(qt_sample_widgets PRIVATE Qt${QT_MAJOR_VERSION}::Core Qt${QT_MAJOR_VERSION}::Gui
                      Qt${QT_MAJOR_VERSION}::Widgets)
