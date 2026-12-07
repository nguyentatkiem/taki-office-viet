; Trình cài Windows (NSIS, electron-builder nạp tự động từ apps/shell/build/installer.nsh).
; Thứ tự trang: Chào mừng (thanh bên + có gì mới) → Thoả thuận sử dụng (MIT, chọn đồng ý) → Thông tin cần biết
;   → Chọn nơi cài (kèm chọn nhanh ổ đĩa) → Tuỳ chọn thêm (biểu tượng Desktop) → Sẵn sàng cài đặt → cài → Hoàn tất.
; Chữ trên các trang: apps/shell/build/installer/*.md|txt → node scripts/installer-text.mjs → .rtf.
; Ảnh thanh bên/đầu trang: scripts/installer-art.py → installerSidebar.bmp, installerHeader.bmp.
; Loại tệp: chỉ thêm vào «Mở bằng» (OpenWithProgids); chỉ nhận làm mặc định khi loại tệp đó chưa có chương trình nào (NFR-07).

!include LogicLib.nsh
!include nsDialogs.nsh
!include FileFunc.nsh
!include WinMessages.nsh

!define TK_TEXT "${BUILD_RESOURCES_DIR}\installer"
!define TK_PROGID "TAKIOfficeViet"
!define TK_DISPLAY "TAKI Office Việt"
!define TK_EXTS ".docx .xlsx .pptx .pdf .html .htm .md .markdown .csv .tsv"
!define EM_SETTEXTEX 0x461

; Luôn cài cho người dùng hiện tại (không cần quyền quản trị) → bỏ trang "cài cho ai" tiếng Anh của electron-builder.
!macro customInstallMode
  StrCpy $isForceCurrentInstall "1"
!macroend

!macro customHeader
  ; productName là "TAKI Office Viet" (không dấu, dùng cho tên tệp); chữ hiển thị trong trình cài dùng tên có dấu.
  !pragma warning push
  !pragma warning disable 6029 ; common.nsh của electron-builder đã đặt Name một lần
  Name "${TK_DISPLAY}"
  !pragma warning pop
  Caption "Cài đặt ${TK_DISPLAY}"
  BrandingText "${TK_DISPLAY} ${VERSION}"
  SetFont "Segoe UI" 9
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Phần dùng chung cho các trang (chỉ có trong trình cài, không có trong trình gỡ)
!ifndef BUILD_UNINSTALLER
  Var tkDesktop        ; "1" tạo biểu tượng Desktop, "0" không tạo, "" (cập nhật tự động) giữ như cũ
  Var tkFontTitle
  Var tkDirText
  Var tkDriveList
  Var tkDriveSel
  Var tkDesktopBox

  ; Chữ nút theo cách nói thường ngày (bộ chữ NSIS tiếng Việt dùng "Tiến >", "< Lùi", "Hủy bỏ").
  !macro tkButtons NEXT
    Push $0
    GetDlgItem $0 $HWNDPARENT 1
    SendMessage $0 ${WM_SETTEXT} 0 "STR:${NEXT}"
    GetDlgItem $0 $HWNDPARENT 3
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Quay lại"
    GetDlgItem $0 $HWNDPARENT 2
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Huỷ"
    Pop $0
  !macroend

  Function tkButtonsNext
    !insertmacro tkButtons "Tiếp tục"
  FunctionEnd

  ; Ảnh thanh bên sắc nét: MUI phóng installerSidebar.bmp (164×314) lên cỡ ô ảnh bằng StretchBlt thô → mờ, răng cưa
  ; (ô ảnh 109u×193u ≈ 190×362 px ở 100%, lớn hơn nữa ở 125–200%). Ở đây thu nhỏ bản 4× (656×1256) đúng bằng cỡ ô
  ; bằng HALFTONE, cắt giữa nếu tỉ lệ lệch. Vào: ô ảnh trên ngăn xếp. Ra: bitmap mới trên ngăn xếp (0 nếu lỗi).
  !define TK_SIDEBAR_W 656
  !define TK_SIDEBAR_H 1256
  Function tkSharpSidebar
    Exch $R0
    Push $R1
    Push $R2
    Push $R3
    Push $R4
    Push $R5
    Push $R6
    Push $R7
    Push $R8
    Push $R9
    InitPluginsDir
    IfFileExists "$PLUGINSDIR\tk-sidebar.bmp" +2
      File "/oname=$PLUGINSDIR\tk-sidebar.bmp" "${BUILD_RESOURCES_DIR}\installerSidebar-4x.bmp"
    System::Call '*(i, i, i, i) p .R1'
    System::Call 'user32::GetClientRect(p R0, p R1)'
    System::Call '*$R1(i, i, i .R2, i .R3)'
    System::Free $R1
    StrCpy $R9 0
    ; LR_LOADFROMFILE | LR_CREATEDIBSECTION
    System::Call 'user32::LoadImageW(p 0, w "$PLUGINSDIR\tk-sidebar.bmp", i 0, i 0, i 0, i 0x2010) p .R4'
    ${If} $R4 != 0
    ${AndIf} $R2 > 0
    ${AndIf} $R3 > 0
      ; Vùng nguồn giữ tỉ lệ ô ảnh: R5,R6 = gốc; R7,R8 = rộng, cao
      IntOp $R1 $R2 * ${TK_SIDEBAR_H}
      IntOp $R5 $R3 * ${TK_SIDEBAR_W}
      ${If} $R1 >= $R5 ; ô ảnh "bè" hơn ảnh → giữ đủ chiều rộng, cắt trên dưới
        StrCpy $R7 ${TK_SIDEBAR_W}
        IntOp $R8 $R3 * ${TK_SIDEBAR_W}
        IntOp $R8 $R8 / $R2
        StrCpy $R5 0
        IntOp $R6 ${TK_SIDEBAR_H} - $R8
        IntOp $R6 $R6 / 2
      ${Else}              ; ô ảnh "cao" hơn ảnh → giữ đủ chiều cao, cắt hai bên
        StrCpy $R8 ${TK_SIDEBAR_H}
        IntOp $R7 $R2 * ${TK_SIDEBAR_H}
        IntOp $R7 $R7 / $R3
        StrCpy $R6 0
        IntOp $R5 ${TK_SIDEBAR_W} - $R7
        IntOp $R5 $R5 / 2
      ${EndIf}
      System::Call 'user32::GetDC(p 0) p .s'
      Pop $R1
      System::Call 'gdi32::CreateCompatibleBitmap(p R1, i R2, i R3) p .R9'
      System::Call 'gdi32::CreateCompatibleDC(p R1) p .s'
      System::Call 'gdi32::CreateCompatibleDC(p R1) p .s'
      System::Call 'user32::ReleaseDC(p 0, p R1)'
      Pop $R1 ; DC nguồn
      Exch $R0 ; đổi ô ảnh lấy DC đích, ô ảnh nằm trên ngăn xếp
      System::Call 'gdi32::SelectObject(p R1, p R4) p .s'
      System::Call 'gdi32::SelectObject(p R0, p R9) p .s'
      System::Call 'gdi32::SetStretchBltMode(p R0, i 4)' ; HALFTONE
      System::Call 'gdi32::SetBrushOrgEx(p R0, i 0, i 0, p 0)'
      System::Call 'gdi32::StretchBlt(p R0, i 0, i 0, i R2, i R3, p R1, i R5, i R6, i R7, i R8, i 0x00CC0020)'
      System::Call 'gdi32::SelectObject(p R0, p s)'
      System::Call 'gdi32::SelectObject(p R1, p s)'
      System::Call 'gdi32::DeleteDC(p R0)'
      System::Call 'gdi32::DeleteDC(p R1)'
      Pop $R0 ; ô ảnh
      SendMessage $R0 0x0172 0 $R9 ; STM_SETIMAGE, IMAGE_BITMAP
    ${EndIf}
    ${If} $R4 != 0
      System::Call 'gdi32::DeleteObject(p R4)'
    ${EndIf}
    StrCpy $R0 $R9
    Pop $R9
    Pop $R8
    Pop $R7
    Pop $R6
    Pop $R5
    Pop $R4
    Pop $R3
    Pop $R2
    Pop $R1
    Exch $R0
  FunctionEnd

  ; IMG: ô ảnh của MUI; BMP: biến MUI giữ bitmap (MUI tự giải phóng khi rời trang → trỏ sang bitmap mới)
  !macro tkSharpen IMG BMP
    Push $0
    Push ${IMG}
    Call tkSharpSidebar
    Pop $0
    ${If} $0 != 0
      System::Call 'gdi32::DeleteObject(p ${BMP})'
      StrCpy ${BMP} $0
    ${EndIf}
    Pop $0
  !macroend

  ; Thư mục cài luôn kết thúc bằng tên ứng dụng: gỡ cài đặt xoá cả thư mục này, không được trỏ thẳng vào ổ/thư mục chung.
  Function tkNormalizeDir
    Exch $0
    Push $1
    Push $2
    ; bỏ "\" cuối
    ${Do}
      StrCpy $1 $0 1 -1
      ${If} $1 == "\"
      ${AndIf} $0 != ""
        StrCpy $0 $0 -1
      ${Else}
        ${ExitDo}
      ${EndIf}
    ${Loop}
    StrLen $1 "${APP_FILENAME}"
    IntOp $1 0 - $1
    StrCpy $2 $0 "" $1
    ${If} $2 != "${APP_FILENAME}"
      StrCpy $0 "$0\${APP_FILENAME}"
    ${EndIf}
    Pop $2
    Pop $1
    Exch $0
  FunctionEnd
!endif

; ---------------------------------------------------------------------------------------------------------------------
; Trang 1 — Chào mừng: ảnh thanh bên + tiêu đề + "Mới ở bản …" (RichEdit cuộn được)
!macro customWelcomePage
  !define MUI_WELCOMEPAGE_TITLE "Chào mừng đến với ${TK_DISPLAY} ${VERSION}"
  !define MUI_WELCOMEPAGE_TITLE_3LINES
  !define MUI_WELCOMEPAGE_TEXT " "
  !define MUI_PAGE_CUSTOMFUNCTION_PRE tkWelcomePre
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW tkWelcomeShow
  !insertmacro MUI_PAGE_WELCOME

  Function tkWelcomePre
    ${If} ${isUpdated}
      Abort
    ${EndIf}
    InitPluginsDir
    File "/oname=$PLUGINSDIR\gioi-thieu.rtf" "${TK_TEXT}\gioi-thieu.rtf"
  FunctionEnd

  Function tkWelcomeShow
    ; Tiêu đề xanh, lớn hơn
    CreateFont $tkFontTitle "Segoe UI" 14 700
    SendMessage $mui.WelcomePage.Title ${WM_SETFONT} $tkFontTitle 1
    SetCtlColors $mui.WelcomePage.Title "1F6FEB" "FFFFFF"
    !insertmacro tkSharpen $mui.WelcomePage.Image $mui.WelcomePage.Image.Bitmap
    ShowWindow $mui.WelcomePage.Text ${SW_HIDE}

    ${NSD_CreateLabel} 120u 50u 195u 20u "Bản ${VERSION}. Cài đặt, tệp gần đây và bản nháp khôi phục được giữ nguyên khi cập nhật."
    Pop $0
    SetCtlColors $0 "5F6368" "FFFFFF"

    ; Ô RichEdit chỉ đọc. Biến NSIS chỉ chứa 1024 ký tự nên đọc cả tệp RTF (toàn ASCII, chữ Việt đã thoát \uN?)
    ; vào một vùng nhớ rồi nạp một lần bằng EM_SETTEXTEX.
    System::Call 'kernel32::LoadLibraryW(w "msftedit.dll") p'
    nsDialogs::CreateControl "RICHEDIT50W" ${WS_CHILD}|${WS_VISIBLE}|${WS_VSCROLL}|${ES_MULTILINE}|${ES_READONLY}|${ES_AUTOVSCROLL} 0 120u 74u 194u 116u ""
    Pop $1
    SendMessage $1 ${EM_SETBKGNDCOLOR} 0 0xFFFFFF
    FileOpen $2 "$PLUGINSDIR\gioi-thieu.rtf" r
    FileSeek $2 0 END $6
    FileSeek $2 0 SET
    IntOp $7 $6 + 1
    System::Alloc $7 ; vùng nhớ đã xoá về 0 → chuỗi kết thúc bằng NUL
    Pop $4
    System::Call 'kernel32::ReadFile(p r2, p r4, i r6, *i .r5, p 0)'
    FileClose $2
    System::Call '*(i 0, i 0) p.r3' ; SETTEXTEX { ST_DEFAULT, CP_ACP }
    System::Call 'user32::SendMessageA(p r1, i ${EM_SETTEXTEX}, p r3, p r4)'
    System::Free $3
    System::Free $4
    SendMessage $1 ${EM_SETSEL} 0 0
    SendMessage $1 ${WM_VSCROLL} 6 0 ; SB_TOP
    !insertmacro tkButtons "Tiếp tục"
  FunctionEnd
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Trang 2, 3 — Thoả thuận sử dụng (MIT, nút chọn đồng ý) và Thông tin cần biết (RTF)
!macro licensePage
  ; assistedInstaller.nsh đã chèn skipPageIfUpdated cho trang này (đặt hàm PRE).
  !define MUI_PAGE_HEADER_TEXT "Thoả thuận sử dụng"
  !define MUI_PAGE_HEADER_SUBTEXT "Hãy đọc các thông tin quan trọng dưới đây trước khi tiếp tục."
  !define MUI_LICENSEPAGE_TEXT_TOP "Hãy đọc giấy phép sử dụng dưới đây. Bạn cần đồng ý với các điều khoản này để tiếp tục cài đặt."
  !define MUI_LICENSEPAGE_TEXT_BOTTOM "Chọn «Tôi đồng ý với giấy phép sử dụng» rồi bấm Tiếp tục để cài ${TK_DISPLAY}."
  !define MUI_LICENSEPAGE_RADIOBUTTONS
  !define MUI_LICENSEPAGE_RADIOBUTTONS_TEXT_ACCEPT "Tôi đồng ý với giấy phép sử dụng"
  !define MUI_LICENSEPAGE_RADIOBUTTONS_TEXT_DECLINE "Tôi không đồng ý"
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW tkButtonsNext
  !insertmacro MUI_PAGE_LICENSE "${TK_TEXT}\giay-phep.rtf"

  !insertmacro skipPageIfUpdated
  !define MUI_PAGE_HEADER_TEXT "Thông tin cần biết"
  !define MUI_PAGE_HEADER_SUBTEXT "Máy cần có gì, dùng cùng Microsoft Office ra sao, dữ liệu nằm ở đâu."
  !define MUI_LICENSEPAGE_TEXT_TOP " "
  !define MUI_LICENSEPAGE_TEXT_BOTTOM "Bấm Tiếp tục khi đã đọc xong."
  !define MUI_LICENSEPAGE_BUTTON "Tiếp tục"
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW tkButtonsNext
  !insertmacro MUI_PAGE_LICENSE "${TK_TEXT}\thong-tin.rtf"
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Trang 4, 5, 6 — đặt sau trang chọn chế độ cài của electron-builder (trang đó đặt lại $INSTDIR mặc định)
!macro customPageAfterChangeDir
  Page custom tkDirCreate tkDirLeave
  Page custom tkTasksCreate tkTasksLeave
  Page custom tkReadyCreate

  ; Các define dưới đây áp cho trang MUI kế tiếp: trang cài (MUI_PAGE_INSTFILES của electron-builder)
  !define MUI_PAGE_HEADER_TEXT "Đang cài đặt"
  !define MUI_PAGE_HEADER_SUBTEXT "Vui lòng chờ trong khi ${TK_DISPLAY} được cài vào máy của bạn."
  !define MUI_INSTFILESPAGE_FINISHHEADER_TEXT "Đã cài xong"
  !define MUI_INSTFILESPAGE_FINISHHEADER_SUBTEXT "${TK_DISPLAY} đã được cài vào máy của bạn."
  !define MUI_INSTFILESPAGE_ABORTHEADER_TEXT "Chưa cài xong"
  !define MUI_INSTFILESPAGE_ABORTHEADER_SUBTEXT "Việc cài đặt đã dừng giữa chừng."
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW tkButtonsNext

  ; ---- Chọn nơi cài đặt ----
  Function tkAddDrive
    ; $9 = "C:\" — chỉ liệt kê ổ đọc được dung lượng
    ClearErrors
    ${DriveSpace} "$9" "/D=F /S=G" $R0
    ${DriveSpace} "$9" "/D=T /S=G" $R1
    ${IfNot} ${Errors}
      StrCpy $R2 $9 2
      ${NSD_CB_AddString} $tkDriveList "Ổ $R2  —  còn trống $R0 GB / $R1 GB"
      StrCpy $R3 $INSTDIR 2
      ${If} $R2 == $R3
        ${NSD_CB_SelectString} $tkDriveList "Ổ $R2  —  còn trống $R0 GB / $R1 GB"
      ${EndIf}
    ${EndIf}
    Push $0
  FunctionEnd

  Function tkDirCreate
    ${If} ${isUpdated}
      Abort
    ${EndIf}
    !insertmacro MUI_HEADER_TEXT "Chọn nơi cài đặt" "Bạn muốn cài ${TK_DISPLAY} vào đâu?"
    nsDialogs::Create 1018
    Pop $0

    ${NSD_CreateIcon} 0u 2u 24u 24u ""
    Pop $1
    System::Call 'shell32::ExtractIconW(p 0, w "$SYSDIR\shell32.dll", i 3) p.r2'
    SendMessage $1 ${STM_SETICON} $2 0
    ${NSD_CreateLabel} 32u 8u 268u 12u "Trình cài đặt sẽ cài ${TK_DISPLAY} vào thư mục sau."
    Pop $1

    ${NSD_CreateLabel} 0u 34u 300u 12u "Bấm Tiếp tục để cài vào đây. Muốn cài vào ổ hoặc thư mục khác, bấm Chọn thư mục."
    Pop $1
    ${NSD_CreateDirRequest} 0u 50u 232u 13u "$INSTDIR"
    Pop $tkDirText
    ${NSD_CreateBrowseButton} 238u 49u 62u 15u "Chọn thư mục…"
    Pop $1
    ${NSD_OnClick} $1 tkDirBrowse

    ${NSD_CreateLabel} 0u 74u 300u 12u "Hoặc chọn nhanh ổ đĩa để cài:"
    Pop $1
    ${NSD_CreateDropList} 0u 86u 232u 80u ""
    Pop $tkDriveList
    ${GetDrives} "HDD" "tkAddDrive"
    ${NSD_OnChange} $tkDriveList tkDriveChanged

    SectionGetSize 0 $1
    IntOp $1 $1 / 1024
    ${NSD_CreateLabel} 0u 110u 300u 12u "Cần ít nhất $1 MB dung lượng trống."
    Pop $1

    !insertmacro tkButtons "Tiếp tục"
    nsDialogs::Show
  FunctionEnd

  Function tkDirBrowse
    ${NSD_GetText} $tkDirText $0
    nsDialogs::SelectFolderDialog "Chọn thư mục để cài ${TK_DISPLAY}" "$0"
    Pop $0
    ${If} $0 != "error"
    ${AndIf} $0 != ""
      Push $0
      Call tkNormalizeDir
      Pop $0
      ${NSD_SetText} $tkDirText "$0"
    ${EndIf}
  FunctionEnd

  Function tkDriveChanged
    ${NSD_GetText} $tkDriveList $0
    StrCpy $tkDriveSel $0 2 2 ; "Ổ C:  — …" → "C:"
    StrCpy $1 $LOCALAPPDATA 2
    ${If} $tkDriveSel == $1
      ${NSD_SetText} $tkDirText "$LOCALAPPDATA\Programs\${APP_FILENAME}"
    ${Else}
      ${NSD_SetText} $tkDirText "$tkDriveSel\${APP_FILENAME}"
    ${EndIf}
  FunctionEnd

  Function tkDirLeave
    ${NSD_GetText} $tkDirText $0
    ; Chỉ nhận đường dẫn tuyệt đối dạng "X:\…" (không nhận đường dẫn mạng \\máy\…)
    StrCpy $1 $0 2 1
    ${If} $1 != ":\"
      MessageBox MB_ICONEXCLAMATION|MB_OK "Hãy chọn một thư mục trên ổ đĩa của máy, ví dụ C:\${APP_FILENAME}."
      Abort
    ${EndIf}
    Push $0
    Call tkNormalizeDir
    Pop $0
    StrCpy $1 $0 3
    ClearErrors
    ${DriveSpace} "$1" "/D=F /S=M" $2
    ${If} ${Errors}
      MessageBox MB_ICONEXCLAMATION|MB_OK "Không đọc được ổ $1. Hãy chọn ổ khác."
      Abort
    ${EndIf}
    SectionGetSize 0 $3
    IntOp $3 $3 / 1024
    ${If} $2 < $3
      MessageBox MB_ICONEXCLAMATION|MB_OK "Ổ $1 chỉ còn trống $2 MB, cần ít nhất $3 MB. Hãy chọn ổ khác."
      Abort
    ${EndIf}
    StrCpy $INSTDIR $0
  FunctionEnd

  ; ---- Tuỳ chọn thêm ----
  Function tkTasksCreate
    ${If} ${isUpdated}
      Abort
    ${EndIf}
    ${If} $tkDesktop == ""
      StrCpy $tkDesktop "1"
    ${EndIf}
    !insertmacro MUI_HEADER_TEXT "Tuỳ chọn thêm" "Bạn muốn trình cài đặt làm thêm việc gì?"
    nsDialogs::Create 1018
    Pop $0
    ${NSD_CreateLabel} 0u 4u 300u 12u "Chọn các việc trình cài đặt sẽ làm thêm khi cài ${TK_DISPLAY}, rồi bấm Tiếp tục."
    Pop $1
    ${NSD_CreateLabel} 0u 24u 300u 12u "Biểu tượng:"
    Pop $1
    ${NSD_CreateCheckbox} 8u 38u 292u 12u "Tạo biểu tượng ${TK_DISPLAY} ngoài màn hình (Desktop)"
    Pop $tkDesktopBox
    ${If} $tkDesktop == "1"
      ${NSD_Check} $tkDesktopBox
    ${EndIf}
    !insertmacro tkButtons "Tiếp tục"
    nsDialogs::Show
  FunctionEnd

  Function tkTasksLeave
    ${NSD_GetState} $tkDesktopBox $0
    ${If} $0 == ${BST_CHECKED}
      StrCpy $tkDesktop "1"
    ${Else}
      StrCpy $tkDesktop "0"
    ${EndIf}
  FunctionEnd

  ; ---- Sẵn sàng cài đặt ----
  Function tkReadyCreate
    ${If} ${isUpdated}
      Abort
    ${EndIf}
    !insertmacro MUI_HEADER_TEXT "Sẵn sàng cài đặt" "Đã sẵn sàng cài ${TK_DISPLAY} vào máy của bạn."
    nsDialogs::Create 1018
    Pop $0
    ${NSD_CreateLabel} 0u 4u 300u 12u "Bấm Cài đặt để bắt đầu, hoặc bấm Quay lại nếu muốn xem lại hay đổi lựa chọn."
    Pop $1

    ${If} $perUserInstallationFolder != ""
      StrCpy $2 "Cài lại / cập nhật bản đang có"
    ${Else}
      StrCpy $2 "Cài mới"
    ${EndIf}
    ${If} $tkDesktop == "1"
      StrCpy $3 "Tạo biểu tượng ${TK_DISPLAY} ngoài màn hình (Desktop)"
    ${Else}
      StrCpy $3 "Không tạo biểu tượng ngoài màn hình"
    ${EndIf}
    StrCpy $4 "Phiên bản:$\r$\n      ${TK_DISPLAY} ${VERSION}$\r$\n      $2$\r$\n$\r$\n"
    StrCpy $4 "$4Nơi cài đặt:$\r$\n      $INSTDIR$\r$\n$\r$\n"
    StrCpy $4 "$4Việc làm thêm:$\r$\n      Biểu tượng:$\r$\n            $3$\r$\n$\r$\n"
    StrCpy $4 "$4Lối tắt trong menu Start:$\r$\n      ${SHORTCUT_NAME}$\r$\n$\r$\n"
    StrCpy $4 "$4Loại tệp:$\r$\n      Thêm ${TK_DISPLAY} vào «Mở bằng» cho ${TK_EXTS}$\r$\n"
    StrCpy $4 "$4      Không đổi chương trình đang mở các tệp này (vd. Microsoft Office, trình đọc PDF)$\r$\n$\r$\n"
    StrCpy $4 "$4Dữ liệu của bạn (cài đặt, tệp gần đây, bản nháp khôi phục):$\r$\n      $APPDATA\${APP_PACKAGE_NAME}$\r$\n      Giữ nguyên khi cập nhật hay gỡ cài đặt."
    nsDialogs::CreateControl ${__NSD_Text_CLASS} ${DEFAULT_STYLES}|${WS_TABSTOP}|${WS_VSCROLL}|${ES_MULTILINE}|${ES_READONLY}|${ES_AUTOVSCROLL} ${WS_EX_CLIENTEDGE} 0u 22u 300u 116u "$4"
    Pop $1
    !insertmacro tkButtons "Cài đặt"
    nsDialogs::Show
  FunctionEnd
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Trang cuối — Hoàn tất (thay trang mặc định của electron-builder, giữ nguyên cách mở ứng dụng sau khi cài)
!macro customFinishPage
  Function StartApp
    ${if} ${isUpdated}
      StrCpy $1 "--updated"
    ${else}
      StrCpy $1 ""
    ${endif}
    ${StdUtils.ExecShellAsUser} $0 "$launchLink" "open" "$1"
  FunctionEnd

  !define MUI_FINISHPAGE_TITLE "Đã cài xong ${TK_DISPLAY}"
  !define MUI_FINISHPAGE_TITLE_3LINES
  !define MUI_FINISHPAGE_TEXT "${TK_DISPLAY} ${VERSION} đã được cài vào máy của bạn. Mở ứng dụng từ menu Start hoặc biểu tượng ngoài màn hình.$\r$\n$\r$\nBấm Hoàn tất để đóng trình cài đặt."
  !define MUI_FINISHPAGE_RUN
  !define MUI_FINISHPAGE_RUN_TEXT "Mở ${TK_DISPLAY} ngay"
  !define MUI_FINISHPAGE_RUN_FUNCTION "StartApp"
  !define MUI_PAGE_CUSTOMFUNCTION_SHOW tkFinishShow
  !insertmacro MUI_PAGE_FINISH

  Function tkFinishShow
    CreateFont $tkFontTitle "Segoe UI" 14 700
    SendMessage $mui.FinishPage.Title ${WM_SETFONT} $tkFontTitle 1
    SetCtlColors $mui.FinishPage.Title "1F6FEB" "FFFFFF"
    !insertmacro tkSharpen $mui.FinishPage.Image $mui.FinishPage.Image.Bitmap
    Push $0
    GetDlgItem $0 $HWNDPARENT 1
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Hoàn tất"
    GetDlgItem $0 $HWNDPARENT 3
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Quay lại"
    GetDlgItem $0 $HWNDPARENT 2
    SendMessage $0 ${WM_SETTEXT} 0 "STR:Huỷ"
    Pop $0
  FunctionEnd
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Cài: biểu tượng Desktop theo lựa chọn; loại tệp chỉ vào «Mở bằng»
!macro tkAssoc EXT DESC
  ; Đọc trước khi ghi: loại tệp đã có chương trình mặc định, chương trình trong «Mở bằng» hay lựa chọn của người dùng chưa?
  ReadRegStr $R0 HKCR "${EXT}" ""
  ReadRegStr $R1 HKCU "Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\${EXT}\UserChoice" "ProgId"
  ClearErrors
  EnumRegValue $R2 HKCR "${EXT}\OpenWithProgids" 0
  WriteRegStr SHELL_CONTEXT "Software\Classes\${TK_PROGID}${EXT}" "" "${DESC}"
  WriteRegStr SHELL_CONTEXT "Software\Classes\${TK_PROGID}${EXT}\DefaultIcon" "" "$appExe,0"
  WriteRegStr SHELL_CONTEXT "Software\Classes\${TK_PROGID}${EXT}\shell\open\command" "" '"$appExe" "%1"'
  WriteRegStr SHELL_CONTEXT "Software\Classes\${EXT}\OpenWithProgids" "${TK_PROGID}${EXT}" ""
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\${APP_EXECUTABLE_FILENAME}\SupportedTypes" "${EXT}" ""
  ; Chỉ nhận làm mặc định khi máy hoàn toàn chưa có chương trình nào cho loại tệp này (không đè, không chen vào lựa chọn có sẵn)
  ${If} $R0 == ""
  ${AndIf} $R1 == ""
  ${AndIf} $R2 == ""
    WriteRegStr SHELL_CONTEXT "Software\Classes\${EXT}" "" "${TK_PROGID}${EXT}"
  ${EndIf}
!macroend

!macro customInstall
  ${If} $tkDesktop == "0"
    WinShell::UninstShortcut "$newDesktopLink"
    Delete "$newDesktopLink"
  ${EndIf}
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\${APP_EXECUTABLE_FILENAME}" "FriendlyAppName" "${TK_DISPLAY}"
  WriteRegStr SHELL_CONTEXT "Software\Classes\Applications\${APP_EXECUTABLE_FILENAME}\shell\open\command" "" '"$appExe" "%1"'
  !insertmacro tkAssoc ".docx" "Văn bản Word"
  !insertmacro tkAssoc ".xlsx" "Bảng tính Excel"
  !insertmacro tkAssoc ".pptx" "Trình chiếu PowerPoint"
  !insertmacro tkAssoc ".pdf" "Tài liệu PDF"
  !insertmacro tkAssoc ".html" "Trang HTML"
  !insertmacro tkAssoc ".htm" "Trang HTML"
  !insertmacro tkAssoc ".md" "Markdown"
  !insertmacro tkAssoc ".markdown" "Markdown"
  !insertmacro tkAssoc ".csv" "Bảng dữ liệu CSV"
  !insertmacro tkAssoc ".tsv" "Bảng dữ liệu TSV"
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
!macroend

; ---------------------------------------------------------------------------------------------------------------------
; Gỡ: xoá đăng ký loại tệp của TAKI (giữ nguyên lựa chọn của chương trình khác). Cập nhật thì giữ.
!macro tkUnassoc EXT
  ReadRegStr $R0 SHELL_CONTEXT "Software\Classes\${EXT}" ""
  ${If} $R0 == "${TK_PROGID}${EXT}"
    DeleteRegValue SHELL_CONTEXT "Software\Classes\${EXT}" ""
  ${EndIf}
  DeleteRegValue SHELL_CONTEXT "Software\Classes\${EXT}\OpenWithProgids" "${TK_PROGID}${EXT}"
  ; Không xoá khoá .ext hay OpenWithProgids: DeleteRegKey /ifempty chỉ xét khoá con, không xét giá trị, nên sẽ xoá luôn
  ; các mục «Mở bằng» của chương trình khác. Chỉ xoá đúng giá trị của TAKI.
  DeleteRegKey SHELL_CONTEXT "Software\Classes\${TK_PROGID}${EXT}"
!macroend

!macro customUnInstall
  ${IfNot} ${isUpdated}
    !insertmacro tkUnassoc ".docx"
    !insertmacro tkUnassoc ".xlsx"
    !insertmacro tkUnassoc ".pptx"
    !insertmacro tkUnassoc ".pdf"
    !insertmacro tkUnassoc ".html"
    !insertmacro tkUnassoc ".htm"
    !insertmacro tkUnassoc ".md"
    !insertmacro tkUnassoc ".markdown"
    !insertmacro tkUnassoc ".csv"
    !insertmacro tkUnassoc ".tsv"
    DeleteRegKey SHELL_CONTEXT "Software\Classes\Applications\${APP_EXECUTABLE_FILENAME}"
    System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
  ${EndIf}
!macroend
