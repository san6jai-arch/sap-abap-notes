REPORT zsd_alv_excel508.

TYPE-POOLS icon.

* SAP GUI for Windows / ABAP 7.40 SP08+
* 第一張工作表 A1:D1 = VBELN MATNR KWMENG VRKME
* 只更新畫面內表，不寫入 SAP 資料庫。
TYPES: BEGIN OF ty_order,
         vbeln  TYPE vbap-vbeln,
         matnr  TYPE vbap-matnr,
         kwmeng TYPE vbap-kwmeng,
         vrkme  TYPE vbap-vrkme,
       END OF ty_order,
       ty_orders TYPE STANDARD TABLE OF ty_order WITH EMPTY KEY.

DATA: gt_orders TYPE ty_orders,
      go_grid   TYPE REF TO cl_gui_alv_grid.

CLASS lcl_report DEFINITION.
  PUBLIC SECTION.
    CLASS-METHODS:
      on_toolbar FOR EVENT toolbar OF cl_gui_alv_grid
        IMPORTING e_object,
      on_command FOR EVENT user_command OF cl_gui_alv_grid
        IMPORTING e_ucomm.
  PRIVATE SECTION.
    CLASS-METHODS:
      read_excel IMPORTING iv_path TYPE string
                 EXPORTING et_orders TYPE ty_orders
                           ev_error TYPE string
                 RAISING cx_fdt_excel_core,
      validate_rows IMPORTING it_sheet TYPE STANDARD TABLE
                    EXPORTING et_orders TYPE ty_orders
                              ev_error TYPE string.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.
  METHOD on_toolbar.
    APPEND VALUE stb_button( butn_type = 3 ) TO e_object->mt_toolbar.
    APPEND VALUE stb_button(
      function  = 'ZIMPORT'
      icon      = icon_import
      text      = '匯入'
      quickinfo = '從 Excel 匯入並取代目前清單'
      butn_type = 0 ) TO e_object->mt_toolbar.
  ENDMETHOD.

  METHOD on_command.
    DATA: lt_files TYPE filetable,
          lv_rc TYPE i,
          lv_action TYPE i,
          lt_new TYPE ty_orders,
          lv_error TYPE string.

    CHECK e_ucomm = 'ZIMPORT'.
    cl_gui_frontend_services=>file_open_dialog(
      EXPORTING
        window_title      = '選擇 Excel 銷售訂單明細'
        default_extension = 'xlsx'
        file_filter       = 'Excel (*.xlsx)|*.xlsx|'
        multiselection    = abap_false
      CHANGING
        file_table        = lt_files
        rc                = lv_rc
        user_action       = lv_action
      EXCEPTIONS
        OTHERS            = 1 ).
    IF sy-subrc <> 0 OR lv_rc < 0.
      MESSAGE '無法開啟選檔視窗，請使用 SAP GUI 前景執行。'
        TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.
    CHECK lv_action = cl_gui_frontend_services=>action_ok
      AND lv_rc = 1 AND lt_files IS NOT INITIAL.

    DATA(lv_path) = CONV string( lt_files[ 1 ]-filename ).
    IF to_lower( lv_path ) NP '*.xlsx'.
      MESSAGE '請選擇 .xlsx 格式的活頁簿。' TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

    TRY.
        read_excel( EXPORTING iv_path = lv_path
                    IMPORTING et_orders = lt_new ev_error = lv_error ).
      CATCH cx_root INTO DATA(lx_error).
        lv_error = lx_error->get_text( ).
    ENDTRY.
    IF lv_error IS NOT INITIAL.
      MESSAGE lv_error TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.
    IF lt_new IS INITIAL.
      MESSAGE '第一張工作表沒有可匯入的明細。' TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.

* 所有資料驗證完成後才替換畫面資料。
    DATA(lt_old) = gt_orders.
    gt_orders = lt_new.
    CALL METHOD go_grid->refresh_table_display
      EXCEPTIONS
        finished = 1
        OTHERS   = 2.
    IF sy-subrc <> 0.
      gt_orders = lt_old.
      MESSAGE '清單更新失敗，已還原原始資料。' TYPE 'S' DISPLAY LIKE 'E'.
      RETURN.
    ENDIF.
    DATA lv_count TYPE i.
    DESCRIBE TABLE gt_orders LINES lv_count.
    MESSAGE s398(00) WITH '匯入成功，共' lv_count '筆明細。'.
  ENDMETHOD.

  METHOD read_excel.
    DATA: lt_binary TYPE solix_tab,
          lv_bytes TYPE i,
          lv_xlsx TYPE xstring.
    FIELD-SYMBOLS <sheet> TYPE STANDARD TABLE.

    CLEAR: et_orders, ev_error.
    cl_gui_frontend_services=>gui_upload(
      EXPORTING filename = iv_path filetype = 'BIN'
      IMPORTING filelength = lv_bytes
      CHANGING data_tab = lt_binary
      EXCEPTIONS OTHERS = 1 ).
    IF sy-subrc <> 0 OR lv_bytes <= 0.
      ev_error = '檔案無法讀取或內容空白，請確認檔案及讀取權限。'.
      RETURN.
    ENDIF.

    CALL FUNCTION 'SCMS_BINARY_TO_XSTRING'
      EXPORTING input_length = lv_bytes
      IMPORTING buffer = lv_xlsx
      TABLES binary_tab = lt_binary
      EXCEPTIONS failed = 1 OTHERS = 2.
    IF sy-subrc <> 0.
      ev_error = '無法轉換檔案內容。'.
      RETURN.
    ENDIF.

    DATA(lo_book) = NEW cl_fdt_xl_spreadsheet(
      document_name = iv_path xdocument = lv_xlsx ).
    lo_book->if_fdt_doc_spreadsheet~get_worksheet_names(
      IMPORTING worksheet_names = DATA(lt_names) ).
    IF lt_names IS INITIAL.
      ev_error = '找不到 Excel 工作表。'.
      RETURN.
    ENDIF.
    DATA(lr_sheet) =
      lo_book->if_fdt_doc_spreadsheet~get_itab_from_worksheet(
        lt_names[ 1 ] ).
    IF lr_sheet IS NOT BOUND.
      ev_error = '無法取得第一張工作表。'.
      RETURN.
    ENDIF.
    ASSIGN lr_sheet->* TO <sheet>.
    IF sy-subrc <> 0 OR <sheet> IS INITIAL.
      ev_error = '第一張工作表沒有資料。'.
      RETURN.
    ENDIF.
    validate_rows( EXPORTING it_sheet = <sheet>
                   IMPORTING et_orders = et_orders ev_error = ev_error ).
  ENDMETHOD.

  METHOD validate_rows.
    DATA: ls_order TYPE ty_order,
          lv_row TYPE i,
          lv_matlen TYPE i,
          lv_qty TYPE string.
    FIELD-SYMBOLS: <a> TYPE any, <b> TYPE any,
                   <c> TYPE any, <d> TYPE any.

    CLEAR: et_orders, ev_error.
    DESCRIBE FIELD ls_order-matnr LENGTH lv_matlen IN CHARACTER MODE.
    LOOP AT it_sheet ASSIGNING FIELD-SYMBOL(<row>).
      lv_row = sy-tabix.
      ASSIGN COMPONENT 'A' OF STRUCTURE <row> TO <a>.
      ASSIGN COMPONENT 'B' OF STRUCTURE <row> TO <b>.
      ASSIGN COMPONENT 'C' OF STRUCTURE <row> TO <c>.
      ASSIGN COMPONENT 'D' OF STRUCTURE <row> TO <d>.
      IF <a> IS NOT ASSIGNED OR <b> IS NOT ASSIGNED OR
         <c> IS NOT ASSIGNED OR <d> IS NOT ASSIGNED.
        ev_error = '請確認 A1:D1 依序為 VBELN、MATNR、KWMENG、VRKME。'.
        RETURN.
      ENDIF.

      DATA(lv_doc) = condense( CONV string( <a> ) ).
      DATA(lv_mat) = condense( CONV string( <b> ) ).
      lv_qty = condense( CONV string( <c> ) ).
      DATA(lv_unit) = condense( CONV string( <d> ) ).
      IF lv_row = 1.
        IF to_upper( lv_doc ) <> 'VBELN' OR
           to_upper( lv_mat ) <> 'MATNR' OR
           to_upper( lv_qty ) <> 'KWMENG' OR
           to_upper( lv_unit ) <> 'VRKME'.
          ev_error = '第 1 列欄名錯誤，請依序使用 VBELN、MATNR、KWMENG、VRKME。'.
          RETURN.
        ENDIF.
        CONTINUE.
      ENDIF.
      IF lv_doc IS INITIAL AND lv_mat IS INITIAL AND
         lv_qty IS INITIAL AND lv_unit IS INITIAL.
        CONTINUE.
      ENDIF.

      IF lv_doc IS INITIAL OR strlen( lv_doc ) > 10.
        ev_error = |第 { lv_row } 列 VBELN 必填，最多 10 碼。|.
        RETURN.
      ENDIF.
      IF lv_mat IS INITIAL OR strlen( lv_mat ) > lv_matlen.
        ev_error = |第 { lv_row } 列 MATNR 必填，最多 { lv_matlen } 碼。|.
        RETURN.
      ENDIF.
      IF strlen( lv_unit ) > 3.
        ev_error = |第 { lv_row } 列 VRKME 最多 3 碼，可留白。|.
        RETURN.
      ENDIF.
      FIND REGEX '^[0-9]+([.][0-9]{1,3})?$' IN lv_qty.
      IF sy-subrc <> 0.
        ev_error = |第 { lv_row } 列 KWMENG 請填非負數，最多 3 位小數。|.
        RETURN.
      ENDIF.

      CLEAR ls_order.
      ls_order-vbeln = lv_doc.
      ls_order-matnr = lv_mat.
      ls_order-vrkme = lv_unit.
      TRY.
          ls_order-kwmeng = lv_qty.
        CATCH cx_sy_conversion_error.
          ev_error = |第 { lv_row } 列 KWMENG 數量超出範圍或格式錯誤。|.
          RETURN.
      ENDTRY.
      APPEND ls_order TO et_orders.
    ENDLOOP.
  ENDMETHOD.
ENDCLASS.

START-OF-SELECTION.
  gt_orders = VALUE #(
    ( vbeln = '100' matnr = 'DXTR1508' kwmeng = 1 )
    ( vbeln = '101' matnr = 'CHLK1508' kwmeng = 2 )
    ( vbeln = '102' matnr = 'CHAN1508' kwmeng = 3 ) ).

  DATA(lt_fcat) = VALUE lvc_t_fcat(
    ( fieldname = 'VBELN' coltext = 'VBELN' datatype = 'CHAR'
      inttype = 'C' outputlen = 14 )
    ( fieldname = 'MATNR' coltext = 'MATNR' datatype = 'CHAR'
      inttype = 'C' outputlen = 24 )
    ( fieldname = 'KWMENG' coltext = 'KWMENG' ref_table = 'VBAP'
      ref_field = 'KWMENG' outputlen = 18 )
    ( fieldname = 'VRKME' coltext = 'VRKME' datatype = 'CHAR'
      inttype = 'C' outputlen = 10 ) ).

  DATA(ls_layout) = VALUE lvc_s_layo(
    zebra = abap_true grid_title = '銷售訂單明細｜Excel 匯入' ).

* 使用標準清單畫面，不需要另建 Screen 0100 或 GUI Status。
  WRITE space.
  CREATE OBJECT go_grid
    EXPORTING i_parent = cl_gui_container=>default_screen.
  SET HANDLER lcl_report=>on_toolbar FOR go_grid.
  SET HANDLER lcl_report=>on_command FOR go_grid.
  go_grid->set_table_for_first_display(
    EXPORTING is_layout = ls_layout
    CHANGING it_outtab = gt_orders it_fieldcatalog = lt_fcat
    EXCEPTIONS OTHERS = 1 ).
  IF sy-subrc <> 0.
    MESSAGE 'ALV 初始化失敗，請檢查欄位目錄。' TYPE 'I'.
  ENDIF.
* END OF REPORT ZSD_ALV_EXCEL508
