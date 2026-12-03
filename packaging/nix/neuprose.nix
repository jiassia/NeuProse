{
  lib,
  appimageTools,
  fetchurl,
}:

let
  version = "0.11.0";
  src = fetchurl {
    url = "file:///path/to/Neuprose-${version}.AppImage";
    hash = lib.fakeHash;
  };
in
appimageTools.wrapType2 {
  pname = "neuprose";
  inherit version src;

  extraPkgs =
    pkgs: with pkgs; [
      libsecret
      nss
    ];

  extraInstallCommands = ''
    install -Dm644 ${../../apps/shell/build/icons/16x16.png} $out/share/icons/hicolor/16x16/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/32x32.png} $out/share/icons/hicolor/32x32/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/48x48.png} $out/share/icons/hicolor/48x48/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/64x64.png} $out/share/icons/hicolor/64x64/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/128x128.png} $out/share/icons/hicolor/128x128/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/256x256.png} $out/share/icons/hicolor/256x256/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/512x512.png} $out/share/icons/hicolor/512x512/apps/neuprose.png
    install -Dm644 ${../../apps/shell/build/icons/1024x1024.png} $out/share/icons/hicolor/1024x1024/apps/neuprose.png
    mkdir -p $out/share/applications
    cat > $out/share/applications/neuprose.desktop <<EOF
    [Desktop Entry]
    Name=Neuprose
    Exec=neuprose %U
    Terminal=false
    Type=Application
    Icon=neuprose
    StartupWMClass=neuprose
    Comment=Unified Neuprose shell: one app hosting the docs and sheets modules behind a home/launcher window
    MimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document;application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;application/vnd.ms-excel.sheet.macroEnabled.12;application/vnd.openxmlformats-officedocument.presentationml.presentation;application/vnd.ms-excel;text/csv;text/tab-separated-values;application/pdf;text/markdown;text/html;
    Categories=Office;
    EOF
  '';

  meta = with lib; {
    description = "AI-native office suite: Word, Excel, PowerPoint, PDF and Markdown in one local app";
    license = licenses.asl20;
    mainProgram = "neuprose";
    platforms = [ "x86_64-linux" ];
    sourceProvenance = with sourceTypes; [ binaryNativeCode ];
  };
}
