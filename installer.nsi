; PDF转Word工具 NSIS 安装脚本（原生 Linux makensis 3.09 构建，无需 Wine）
; 遵循 ASCII staging 约定：OutFile 用 ASCII 名，payload 暂存 exe 用 Pdf2WordStudio.exe，
; 安装时使用 File /oname=PDF转Word工具.exe 恢复中文程序名，避开 makensis 3.09 中文文件名 segfault。
Unicode True
RequestExecutionLevel admin
SetCompressor lzma

!include "MUI2.nsh"
!include "FileFunc.nsh"

!define PRODUCT_NAME "PDF转Word工具"
!define PRODUCT_VERSION "1.0.0"
!define PRODUCT_PUBLISHER "PDF2Word Studio"
!define PRODUCT_EXE "PDF转Word工具.exe"
!define STAGED_EXE "Pdf2WordStudio.exe"
!define UNINSTALL_KEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\${PRODUCT_NAME}"

Name "${PRODUCT_NAME} ${PRODUCT_VERSION}"
OutFile "release/Pdf2WordTool-1.0.0-Win11-x64-Setup.exe"
InstallDir "$PROGRAMFILES64\${PRODUCT_NAME}"
InstallDirRegKey HKLM "${UNINSTALL_KEY}" "InstallLocation"
ShowInstDetails show
ShowUnInstDetails show

!define MUI_ICON "resources/icons/icon.ico"
!define MUI_UNICON "resources/icons/icon.ico"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_DIRECTORY
!insertmacro MUI_PAGE_INSTFILES
!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_TEXT "立即启动 PDF转Word工具"
!define MUI_FINISHPAGE_RUN_FUNCTION LaunchAppAsUser
!insertmacro MUI_PAGE_FINISH

!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES

!insertmacro MUI_LANGUAGE "SimpChinese"

Function LaunchAppAsUser
  ; 通过非提权的 explorer.exe 启动主程序，自动以当前桌面用户标准权限运行：
  ; 1. 避免 Windows UIPI 拦截从普通资源管理器拖入 PDF 文件；
  ; 2. 确保用户配置保存在当前桌面用户目录而非管理员账户目录。
  Exec '"$WINDIR\explorer.exe" "$INSTDIR\${PRODUCT_EXE}"'
FunctionEnd

Section "主程序与离线转换引擎" SEC_MAIN
  SectionIn RO
  SetShellVarContext all
  SetOutPath "$INSTDIR"
  File /r /x ${STAGED_EXE} "release/win-staged/*"
  File /oname=${PRODUCT_EXE} "release/win-staged/${STAGED_EXE}"
  WriteUninstaller "$INSTDIR\Uninstall.exe"

  ${GetSize} "$INSTDIR" "/S=0K" $0 $1 $2
  IntFmt $0 "0x%08X" $0

  WriteRegStr HKLM "${UNINSTALL_KEY}" "DisplayName" "${PRODUCT_NAME}"
  WriteRegStr HKLM "${UNINSTALL_KEY}" "DisplayVersion" "${PRODUCT_VERSION}"
  WriteRegStr HKLM "${UNINSTALL_KEY}" "Publisher" "${PRODUCT_PUBLISHER}"
  WriteRegStr HKLM "${UNINSTALL_KEY}" "DisplayIcon" "$INSTDIR\${PRODUCT_EXE}"
  WriteRegStr HKLM "${UNINSTALL_KEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKLM "${UNINSTALL_KEY}" "UninstallString" '"$INSTDIR\Uninstall.exe"'
  WriteRegDWORD HKLM "${UNINSTALL_KEY}" "EstimatedSize" "$0"
  WriteRegDWORD HKLM "${UNINSTALL_KEY}" "NoModify" 1
  WriteRegDWORD HKLM "${UNINSTALL_KEY}" "NoRepair" 1

  CreateDirectory "$SMPROGRAMS\${PRODUCT_NAME}"
  CreateShortcut "$SMPROGRAMS\${PRODUCT_NAME}\${PRODUCT_NAME}.lnk" "$INSTDIR\${PRODUCT_EXE}"
  CreateShortcut "$SMPROGRAMS\${PRODUCT_NAME}\卸载 ${PRODUCT_NAME}.lnk" "$INSTDIR\Uninstall.exe"
  CreateShortcut "$DESKTOP\${PRODUCT_NAME}.lnk" "$INSTDIR\${PRODUCT_EXE}"
SectionEnd

Section "Uninstall"
  SetShellVarContext all
  Delete "$DESKTOP\${PRODUCT_NAME}.lnk"
  Delete "$SMPROGRAMS\${PRODUCT_NAME}\${PRODUCT_NAME}.lnk"
  Delete "$SMPROGRAMS\${PRODUCT_NAME}\卸载 ${PRODUCT_NAME}.lnk"
  RMDir "$SMPROGRAMS\${PRODUCT_NAME}"

  ; 严格按安装清单逐文件删除并自底向上非递归 RMDir，全程不使用 RMDir /r，
  ; 彻底杜绝用户自定义安装到已有非空目录（含同名 resources/locales）时误删其他文件
  !include "release/uninstall_files.nsh"

  DeleteRegKey HKLM "${UNINSTALL_KEY}"
SectionEnd
