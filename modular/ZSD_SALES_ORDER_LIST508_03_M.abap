REPORT ZSD_SALES_ORDER_LIST508_03_M.

* 客戶名稱與物料說明｜本地類別版
TABLES: vbak, vbap.

TYPES: BEGIN OF ty_order,
         bstnk  TYPE vbak-bstnk,
         audat  TYPE vbak-audat,
         auart  TYPE vbak-auart,
         vbeln  TYPE vbak-vbeln,
         posnr  TYPE vbap-posnr,
         kunnr  TYPE vbak-kunnr,
         name1  TYPE kna1-name1,
         matnr  TYPE vbap-matnr,
         maktx  TYPE makt-maktx,
         kwmeng TYPE vbap-kwmeng,
         vrkme  TYPE vbap-vrkme,
       END OF ty_order.
TYPES ty_orders TYPE STANDARD TABLE OF ty_order WITH DEFAULT KEY.

* 選擇畫面：六組可複選的查詢條件
SELECTION-SCREEN BEGIN OF BLOCK b1
  WITH FRAME TITLE gv_title.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl1 FOR FIELD s_vbeln.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_vbeln FOR vbak-vbeln.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl2 FOR FIELD s_audat.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_audat FOR vbak-audat.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl3 FOR FIELD s_kunnr.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_kunnr FOR vbak-kunnr.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl4 FOR FIELD s_auart.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_auart FOR vbak-auart DEFAULT 'OR'.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl5 FOR FIELD s_matnr.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_matnr FOR vbap-matnr.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN BEGIN OF LINE.
SELECTION-SCREEN COMMENT 1(28) lbl6 FOR FIELD s_vkorg.
SELECTION-SCREEN POSITION 33.
SELECT-OPTIONS s_vkorg FOR vbak-vkorg.
SELECTION-SCREEN END OF LINE.

SELECTION-SCREEN END OF BLOCK b1.

* 模組一：依選擇畫面條件取得訂單明細
CLASS lcl_orders DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS read_orders RETURNING VALUE(rt_orders) TYPE ty_orders.
ENDCLASS.

CLASS lcl_orders IMPLEMENTATION.
  METHOD read_orders.
    SELECT a~bstnk
           a~audat
           a~auart
           a~vbeln
           b~posnr
           a~kunnr
           c~name1
           b~matnr
           d~maktx
           b~kwmeng
           b~vrkme

      INTO TABLE rt_orders

      FROM vbak AS a

      INNER JOIN vbap AS b
        ON a~vbeln = b~vbeln

      LEFT OUTER JOIN kna1 AS c
        ON a~kunnr = c~kunnr

      LEFT OUTER JOIN makt AS d
        ON b~matnr = d~matnr
        AND d~spras = sy-langu

      WHERE a~vbeln IN s_vbeln
        AND a~audat IN s_audat
        AND a~kunnr IN s_kunnr
        AND a~auart IN s_auart
        AND b~matnr IN s_matnr
        AND a~vkorg IN s_vkorg
        AND a~vbtyp = 'C'

      ORDER BY a~vbeln b~posnr.
  ENDMETHOD.
ENDCLASS.

* 模組二：建立、設定及顯示 SALV
CLASS lcl_alv DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS display
      CHANGING ct_orders TYPE ty_orders
      RAISING cx_salv_msg.
  PRIVATE SECTION.
    CLASS-METHODS configure
      IMPORTING io_alv TYPE REF TO cl_salv_table
                iv_count TYPE i.
    CLASS-METHODS build_title
      IMPORTING iv_count TYPE i
      RETURNING VALUE(rv_title) TYPE lvc_title.
    CLASS-METHODS set_labels
      IMPORTING io_columns TYPE REF TO cl_salv_columns_table.
    CLASS-METHODS set_column
      IMPORTING io_columns       TYPE REF TO cl_salv_columns_table
                VALUE(iv_field)  TYPE lvc_fname
                VALUE(iv_short)  TYPE scrtext_s
                VALUE(iv_medium) TYPE scrtext_m
                VALUE(iv_long)   TYPE scrtext_l.
ENDCLASS.

CLASS lcl_alv IMPLEMENTATION.
  METHOD display.
    DATA lo_alv TYPE REF TO cl_salv_table.
    cl_salv_table=>factory(
      IMPORTING r_salv_table = lo_alv
      CHANGING  t_table      = ct_orders ).
    configure( io_alv = lo_alv iv_count = lines( ct_orders ) ).
    lo_alv->display( ).
  ENDMETHOD.

  METHOD configure.
    DATA: lo_functions TYPE REF TO cl_salv_functions_list,
          lo_columns   TYPE REF TO cl_salv_columns_table,
          lo_settings  TYPE REF TO cl_salv_display_settings.

    lo_functions = io_alv->get_functions( ).
    lo_functions->set_all( abap_true ).
    lo_columns = io_alv->get_columns( ).
    set_labels( io_columns = lo_columns ).
    lo_columns->set_optimize( abap_true ).
    lo_settings = io_alv->get_display_settings( ).
    lo_settings->set_list_header( build_title( iv_count ) ).
    lo_settings->set_striped_pattern( abap_true ).
  ENDMETHOD.

  METHOD build_title.
    DATA lv_num TYPE c LENGTH 12.
    WRITE iv_count TO lv_num.
    CONDENSE lv_num.
    CONCATENATE '銷售訂單清單（共' lv_num '筆明細）'
      INTO rv_title SEPARATED BY space.
  ENDMETHOD.

  METHOD set_labels.
    set_column( io_columns = io_columns
                iv_field   = 'BSTNK'
                iv_short   = '客戶參考'
                iv_medium  = '客戶參考編號'
                iv_long    = '客戶參考編號' ).
    set_column( io_columns = io_columns
                iv_field   = 'AUDAT'
                iv_short   = '文件日期'
                iv_medium  = '文件日期'
                iv_long    = '文件日期' ).
    set_column( io_columns = io_columns
                iv_field   = 'AUART'
                iv_short   = '文件類型'
                iv_medium  = '銷售文件類型'
                iv_long    = '銷售文件類型' ).
    set_column( io_columns = io_columns
                iv_field   = 'VBELN'
                iv_short   = '訂單編號'
                iv_medium  = '銷售訂單編號'
                iv_long    = '銷售訂單編號' ).
    set_column( io_columns = io_columns
                iv_field   = 'POSNR'
                iv_short   = '項目編號'
                iv_medium  = '項目編號'
                iv_long    = '項目編號' ).
    set_column( io_columns = io_columns
                iv_field   = 'KUNNR'
                iv_short   = '客戶編號'
                iv_medium  = '客戶編號'
                iv_long    = '售達方（客戶編號）' ).
    set_column( io_columns = io_columns
                iv_field   = 'NAME1'
                iv_short   = '客戶名稱'
                iv_medium  = '客戶名稱'
                iv_long    = '客戶名稱' ).
    set_column( io_columns = io_columns
                iv_field   = 'MATNR'
                iv_short   = '物料編號'
                iv_medium  = '物料編號'
                iv_long    = '物料編號' ).
    set_column( io_columns = io_columns
                iv_field   = 'MAKTX'
                iv_short   = '物料名稱'
                iv_medium  = '物料名稱'
                iv_long    = '物料名稱' ).
    set_column( io_columns = io_columns
                iv_field   = 'KWMENG'
                iv_short   = '訂購數量'
                iv_medium  = '訂購數量'
                iv_long    = '訂購數量' ).
    set_column( io_columns = io_columns
                iv_field   = 'VRKME'
                iv_short   = '銷售單位'
                iv_medium  = '銷售單位'
                iv_long    = '銷售單位' ).
  ENDMETHOD.

  METHOD set_column.
    DATA lo_column TYPE REF TO cl_salv_column.
    TRY.
        lo_column = io_columns->get_column( iv_field ).
        lo_column->set_short_text( iv_short ).
        lo_column->set_medium_text( iv_medium ).
        lo_column->set_long_text( iv_long ).
      CATCH cx_salv_not_found.
        MESSAGE '找不到指定的報表欄位。' TYPE 'I'.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.

* 模組三：控制查詢流程，處理查無資料及 SALV 例外
CLASS lcl_report DEFINITION FINAL.
  PUBLIC SECTION.
    CLASS-METHODS run.
ENDCLASS.

CLASS lcl_report IMPLEMENTATION.
  METHOD run.
    DATA: lt_orders TYPE ty_orders,
          lx_error  TYPE REF TO cx_salv_msg,
          lv_error  TYPE string.

    lt_orders = lcl_orders=>read_orders( ).
    IF lt_orders IS INITIAL.
      MESSAGE '查無符合條件的銷售訂單。' TYPE 'I'.
      RETURN.
    ENDIF.

    TRY.
        lcl_alv=>display( CHANGING ct_orders = lt_orders ).
      CATCH cx_salv_msg INTO lx_error.
        lv_error = lx_error->get_text( ).
        MESSAGE lv_error TYPE 'I'.
    ENDTRY.
  ENDMETHOD.
ENDCLASS.

INITIALIZATION.

  gv_title = '銷售訂單查詢條件'.

  lbl1 = '銷售訂單編號'.
  lbl2 = '文件日期'.
  lbl3 = '售達方（客戶）'.
  lbl4 = '銷售文件類型'.
  lbl5 = '物料編號'.
  lbl6 = '銷售組織'.

START-OF-SELECTION.
  lcl_report=>run( ).
* END OF REPORT ZSD_SALES_ORDER_LIST508_03_M
