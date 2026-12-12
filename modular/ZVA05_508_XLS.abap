REPORT ZVA05_508_XLS.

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

* 模組一：處理工作表資料。所有明細通過才傳回整批訂單。
CLASS lcl_validator DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS validate_rows
      IMPORTING it_sheet  TYPE STANDARD TABLE
      EXPORTING et_orders TYPE ty_orders
                ev_error  TYPE string.
  PRIVATE SECTION.
    TYPES: BEGIN OF ty_cells,
             doc  TYPE string,
             mat  TYPE string,
             qty  TYPE string,
             unit TYPE string,
           END OF ty_cells.
    CLASS-METHODS parse_order
      IMPORTING is_cells TYPE ty_cells
                iv_row   TYPE i
      EXPORTING es_order TYPE ty_order
                ev_error TYPE string.
ENDCLASS.

CLASS lcl_validator IMPLEMENTATION.
  METHOD validate_rows.
    DATA: lt_valid TYPE ty_orders,
          ls_order TYPE ty_order,
          ls_cells TYPE ty_cells,
          lv_row   TYPE i.
    FIELD-SYMBOLS: <a> TYPE any, <b> TYPE any,
                   <c> TYPE any, <d> TYPE any.

    CLEAR: et_orders, ev_error.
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

      ls_cells-doc  = condense( CONV string( <a> ) ).
      ls_cells-mat  = condense( CONV string( <b> ) ).
      ls_cells-qty  = condense( CONV string( <c> ) ).
      ls_cells-unit = condense( CONV string( <d> ) ).

      IF lv_row = 1.
        IF to_upper( ls_cells-doc ) <> 'VBELN' OR
           to_upper( ls_cells-mat ) <> 'MATNR' OR
           to_upper( ls_cells-qty ) <> 'KWMENG' OR
           to_upper( ls_cells-unit ) <> 'VRKME'.
          ev_error = '第 1 列欄名錯誤，請依序使用 VBELN、MATNR、KWMENG、VRKME。'.
          RETURN.
        ENDIF.
        CONTINUE.
      ENDIF.
      CHECK ls_cells IS NOT INITIAL.
      parse_order( EXPORTING is_cells = ls_cells iv_row = lv_row
                   IMPORTING es_order = ls_order ev_error = ev_error ).
      IF ev_error IS NOT INITIAL.
        RETURN.
      ENDIF.
      APPEND ls_order TO lt_valid.
    ENDLOOP.
    IF lt_valid IS INITIAL.
      ev_error = '第一張工作表沒有可匯入的明細。'.
      RETURN.
    ENDIF.
    et_orders = lt_valid.
  ENDMETHOD.

  METHOD parse_order.
    DATA lv_matlen TYPE i.
    CLEAR: es_order, ev_error.
    DESCRIBE FIELD es_order-matnr LENGTH lv_matlen IN CHARACTER MODE.
    IF is_cells-doc IS INITIAL OR strlen( is_cells-doc ) > 10.
      ev_error = |第 { iv_row } 列 VBELN 必填，最多 10 碼。|.
      RETURN.
    ENDIF.
    IF is_cells-mat IS INITIAL OR strlen( is_cells-mat ) > lv_matlen.
      ev_error = |第 { iv_row } 列 MATNR 必填，最多 { lv_matlen } 碼。|.
      RETURN.
    ENDIF.
    IF strlen( is_cells-unit ) > 3.
      ev_error = |第 { iv_row } 列 VRKME 最多 3 碼，可留白。|.
      RETURN.
    ENDIF.
    FIND REGEX '^[0-9]+([.][0-9]{1,3})?$' IN is_cells-qty.
    IF sy-subrc <> 0.
      ev_error = |第 { iv_row } 列 KWMENG 請填非負數，最多 3 位小數。|.
      RETURN.
    ENDIF.

    es_order-vbeln = is_cells-doc.
    es_order-matnr = is_cells-mat.
    es_order-vrkme = is_cells-unit.
    TRY.
        es_order-kwmeng = is_cells-qty.
      CATCH cx_sy_conversion_error.
        ev_error = |第 { iv_row } 列 KWMENG 數量超出範圍或格式錯誤。|.
        RETURN.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.

* 模組二：選擇本機活頁簿、讀取二進位內容、解析第一張工作表。
CLASS lcl_excel DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS choose_file RETURNING VALUE(rv_path) TYPE string.
    CLASS-METHODS read_excel
      IMPORTING iv_path  TYPE string
      EXPORTING er_sheet TYPE REF TO data
                ev_error TYPE string
      RAISING   cx_fdt_excel_core.
  PRIVATE SECTION.
    CLASS-METHODS upload_binary
      IMPORTING iv_path  TYPE string
      EXPORTING ev_xlsx  TYPE xstring
                ev_error TYPE string.
ENDCLASS.

CLASS lcl_excel IMPLEMENTATION.
  METHOD choose_file.
    DATA: lt_files TYPE filetable,
          lv_rc TYPE i,
          lv_action TYPE i.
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
    rv_path = lv_path.
  ENDMETHOD.

  METHOD upload_binary.
    DATA: lt_binary TYPE solix_tab,
          lv_bytes TYPE i.
    CLEAR: ev_xlsx, ev_error.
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
      IMPORTING buffer = ev_xlsx
      TABLES binary_tab = lt_binary
      EXCEPTIONS failed = 1 OTHERS = 2.
    IF sy-subrc <> 0.
      ev_error = '無法轉換檔案內容。'.
      RETURN.
    ENDIF.
  ENDMETHOD.

  METHOD read_excel.
    DATA lv_xlsx TYPE xstring.
    CLEAR: er_sheet, ev_error.
    upload_binary( EXPORTING iv_path = iv_path
                   IMPORTING ev_xlsx = lv_xlsx ev_error = ev_error ).
    CHECK ev_error IS INITIAL.

    DATA(lo_book) = NEW cl_fdt_xl_spreadsheet(
      document_name = iv_path xdocument = lv_xlsx ).
    lo_book->if_fdt_doc_spreadsheet~get_worksheet_names(
      IMPORTING worksheet_names = DATA(lt_names) ).
    IF lt_names IS INITIAL.
      ev_error = '找不到 Excel 工作表。'.
      RETURN.
    ENDIF.
    er_sheet =
      lo_book->if_fdt_doc_spreadsheet~get_itab_from_worksheet(
        lt_names[ 1 ] ).
    IF er_sheet IS NOT BOUND.
      ev_error = '無法取得第一張工作表。'.
      RETURN.
    ENDIF.
  ENDMETHOD.
ENDCLASS.

* 模組三：ALV 畫面、事件及匯入流程。
CLASS lcl_report DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS run.
  PRIVATE SECTION.
    CONSTANTS gc_import TYPE syucomm VALUE 'ZIMPORT'.
    CLASS-DATA: gt_orders TYPE ty_orders,
                go_grid   TYPE REF TO cl_gui_alv_grid.
    CLASS-METHODS:
      initial_orders RETURNING VALUE(rt_orders) TYPE ty_orders,
      field_catalog RETURNING VALUE(rt_fcat) TYPE lvc_t_fcat,
      display_grid,
      import_orders,
      replace_orders IMPORTING it_new TYPE ty_orders,
      on_toolbar FOR EVENT toolbar OF cl_gui_alv_grid
        IMPORTING e_object,
      on_command FOR EVENT user_command OF cl_gui_alv_grid
        IMPORTING e_ucomm.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.
  METHOD run.
    gt_orders = initial_orders( ).
    display_grid( ).
  ENDMETHOD.

  METHOD initial_orders.
    rt_orders = VALUE #(
      ( vbeln = '100' matnr = 'DXTR1508' kwmeng = 1 )
      ( vbeln = '101' matnr = 'CHLK1508' kwmeng = 2 )
      ( vbeln = '102' matnr = 'CHAN1508' kwmeng = 3 ) ).
  ENDMETHOD.

  METHOD field_catalog.
    rt_fcat = VALUE lvc_t_fcat(
      ( fieldname = 'VBELN' coltext = 'VBELN' datatype = 'CHAR'
        inttype = 'C' outputlen = 14 )
      ( fieldname = 'MATNR' coltext = 'MATNR' datatype = 'CHAR'
        inttype = 'C' outputlen = 24 )
      ( fieldname = 'KWMENG' coltext = 'KWMENG' ref_table = 'VBAP'
        ref_field = 'KWMENG' outputlen = 18 )
      ( fieldname = 'VRKME' coltext = 'VRKME' datatype = 'CHAR'
        inttype = 'C' outputlen = 10 ) ).
  ENDMETHOD.

  METHOD display_grid.
    DATA(lt_fcat) = field_catalog( ).
    DATA(ls_layout) = VALUE lvc_s_layo(
      zebra = abap_true grid_title = '銷售訂單明細｜Excel 匯入' ).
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
  ENDMETHOD.

  METHOD on_toolbar.
    APPEND VALUE stb_button( butn_type = 3 ) TO e_object->mt_toolbar.
    APPEND VALUE stb_button(
      function  = gc_import
      icon      = icon_import
      text      = '匯入'
      quickinfo = '從 Excel 匯入並取代目前清單'
      butn_type = 0 ) TO e_object->mt_toolbar.
  ENDMETHOD.

  METHOD on_command.
    IF e_ucomm = gc_import.
      import_orders( ).
    ENDIF.
  ENDMETHOD.

  METHOD import_orders.
    DATA: lr_sheet TYPE REF TO data,
          lt_new   TYPE ty_orders,
          lv_error TYPE string.
    FIELD-SYMBOLS <sheet> TYPE STANDARD TABLE.

    DATA(lv_path) = lcl_excel=>choose_file( ).
* 取消時保留原本清單。
    CHECK lv_path IS NOT INITIAL.
    TRY.
        lcl_excel=>read_excel(
          EXPORTING iv_path = lv_path
          IMPORTING er_sheet = lr_sheet ev_error = lv_error ).
        IF lv_error IS INITIAL AND lr_sheet IS BOUND.
          ASSIGN lr_sheet->* TO <sheet>.
          IF sy-subrc = 0.
            lcl_validator=>validate_rows(
              EXPORTING it_sheet = <sheet>
              IMPORTING et_orders = lt_new ev_error = lv_error ).
          ELSE.
            lv_error = '無法讀取工作表資料。'.
          ENDIF.
        ENDIF.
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
    replace_orders( it_new = lt_new ).
  ENDMETHOD.

  METHOD replace_orders.
* 所有資料驗證完成後才替換畫面資料。
    DATA(lt_old) = gt_orders.
    gt_orders = it_new.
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
ENDCLASS.

* 主程式：使用標準清單畫面，無須另建 Screen 或 GUI Status。
START-OF-SELECTION.
  WRITE space.
  lcl_report=>run( ).
* END OF REPORT ZVA05_508_XLS
