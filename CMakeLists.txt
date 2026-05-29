cmake_minimum_required(VERSION 4.2)
project(untitled C)

set(CMAKE_C_STANDARD 11)

add_executable(untitled WIN32 main.c)

set_target_properties(untitled PROPERTIES
        WIN32_EXECUTABLE TRUE
)

target_link_libraries(untitled PRIVATE
        comctl32
        user32
        gdi32
        comdlg32
        shell32
        crypt32
)

if (MINGW)
    target_link_options(untitled PRIVATE -municode -mwindows)
endif()
