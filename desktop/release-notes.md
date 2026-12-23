**Windows** (x64): `VibeOffice-Windows-x64.zip` holds `VibeOfficeSetup.exe`, which installs VibeOffice for you, without administrator rights: desktop and Start menu shortcuts, Open with and Default apps for .docx, .xlsx and .pptx, and Uninstall in Apps & features. It needs the Microsoft Edge WebView2 runtime, which Windows 10 and 11 include.

**macOS** (13 Ventura or later, Apple silicon and Intel): open `VibeOffice-macOS.dmg` and drag VibeOffice to Applications. It is signed and notarized; .docx, .xlsx and .pptx files list it under Open With.

**Linux** (glibc 2.35+, GTK 3 and WebKitGTK 4.1)

- On Intel or AMD, download `VibeOffice-Linux-x86_64.AppImage`.
- On 64-bit ARM, download `VibeOffice-Linux-arm64.AppImage`.

Make the file executable in Properties or with `chmod +x`, then open it. Without FUSE, run it with `--appimage-extract-and-run`. If WebKitGTK is missing, use `sudo apt install libwebkit2gtk-4.1-0` on Ubuntu or Debian, or `sudo dnf install webkit2gtk4.1` on Fedora.
