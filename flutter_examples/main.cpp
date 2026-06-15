// Exemplo de referência para windows/runner/main.cpp
// Copie/adapte para o seu projeto Flutter em windows/runner/main.cpp

#include <flutter/dart_project.h>
#include <flutter/flutter_view_controller.h>
#include <windows.h>

#include "flutter_window.h"
#include "utils.h"

int APIENTRY wWinMain(_In_ HINSTANCE instance, _In_opt_ HINSTANCE prev,
                      _In_ wchar_t *command_line, _In_ int show_command) {
  // Attach to console when present (e.g., 'flutter run') or create a
  // new console when running with a debugger.
  if (!::AttachConsole(ATTACH_PARENT_PROCESS) && ::IsDebuggerPresent()) {
    CreateAndAttachConsole();
  }

  // Initialize COM, so that it is available for use in the library and/or
  // plugins.
  ::CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);

  flutter::DartProject project(L"data");

  std::vector<std::string> command_line_arguments =
      GetCommandLineArguments();

  // Parse flags especiais para integração VB6
  bool hidden = false;
  bool frameless = false;

  for (const auto& arg : command_line_arguments) {
    // Aceita tanto --hidden quanto hidden (compatibilidade VS Code)
    if (arg == "--hidden" || arg == "hidden") {
      hidden = true;
    }
    if (arg == "--frameless" || arg == "frameless") {
      frameless = true;
    }
  }

  project.set_dart_entrypoint_arguments(std::move(command_line_arguments));

  FlutterWindow window(project);
  Win32Window::Point origin(10, 10);
  Win32Window::Size size(1280, 720);

  // IMPORTANTE: Usar título único para FindWindow() do VB6
  if (!window.Create(L"NomeAppFlutter", origin, size)) {
    return EXIT_FAILURE;
  }

  // Obter handle da janela
  HWND hwnd = window.GetHandle();

  // Aplicar flags de integração VB6
  if (frameless) {
    // Remover bordas e decorações
    LONG style = GetWindowLong(hwnd, GWL_STYLE);
    style &= ~(WS_CAPTION | WS_THICKFRAME | WS_MINIMIZE | WS_MAXIMIZE | WS_SYSMENU);
    SetWindowLong(hwnd, GWL_STYLE, style);
    SetWindowPos(hwnd, NULL, 0, 0, 0, 0,
                 SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOOWNERZORDER);
  }

  if (hidden) {
    // Iniciar oculto (será mostrado após SetParent do VB6)
    ShowWindow(hwnd, SW_HIDE);
  } else {
    window.SetQuitOnClose(true);
    ShowWindow(hwnd, show_command);
  }

  ::MSG msg;
  while (::GetMessage(&msg, nullptr, 0, 0)) {
    ::TranslateMessage(&msg);
    ::DispatchMessage(&msg);
  }

  ::CoUninitialize();
  return EXIT_SUCCESS;
}
