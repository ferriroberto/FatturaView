cmake_minimum_required(VERSION 3.20)
project(FatturaView VERSION 1.4.3 LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_AUTOMOC ON)
set(CMAKE_AUTORCC ON)
if(NOT CMAKE_BUILD_TYPE)
    set(CMAKE_BUILD_TYPE Release)
endif()

find_package(Qt6 6.2 REQUIRED COMPONENTS Core Widgets Network PrintSupport WebEngineWidgets)
find_package(OpenSSL REQUIRED)
find_package(PkgConfig REQUIRED)
pkg_check_modules(XML REQUIRED IMPORTED_TARGET libxml-2.0 libxslt libzip)

add_executable(fatturaview
    src/main.cpp src/MainWindow.cpp src/MainWindow.h src/WebSicuro.h
    src/FatturaParser.cpp src/FatturaParser.h src/Aggiornamenti.cpp src/Aggiornamenti.h resources.qrc)
target_compile_definitions(fatturaview PRIVATE FATTURAVIEW_VERSION="${PROJECT_VERSION}")
target_compile_options(fatturaview PRIVATE -Wall -Wextra)
target_link_libraries(fatturaview PRIVATE
    Qt6::Widgets Qt6::Network Qt6::PrintSupport Qt6::WebEngineWidgets OpenSSL::Crypto PkgConfig::XML)

include(GNUInstallDirs)
install(TARGETS fatturaview DESTINATION ${CMAKE_INSTALL_BINDIR})
install(DIRECTORY ../Resources DESTINATION ${CMAKE_INSTALL_DATADIR}/fatturaview FILES_MATCHING PATTERN "*.xsl")
install(FILES ../LICENSE DESTINATION ${CMAKE_INSTALL_DATADIR}/fatturaview)
install(FILES packaging/fatturaview.desktop DESTINATION ${CMAKE_INSTALL_DATADIR}/applications)
install(FILES packaging/fatturaview.png DESTINATION ${CMAKE_INSTALL_DATADIR}/icons/hicolor/256x256/apps)
