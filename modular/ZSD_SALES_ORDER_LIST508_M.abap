REPORT ZSD_SALES_ORDER_LIST508_M.

* 銷售訂單明細查詢｜本地類別版
TABLES: vbak, vbap.

TYPES: BEGIN OF ty_order,
         bstnk   TYPE vbak-bstnk,
         audat   TYPE vbak-audat,
         auart   TYPE vbak-auart,
         vbeln   TYPE vbak-vbeln,
         posnr   TYPE vbap-posnr,
         kunnr   TYPE vbak-kunnr,
         matnr   TYPE vbap-matnr,
         kwmeng  TYPE vbap-kwmeng,
         vrkme   TYPE vbap-vrkme,
       END OF ty_order.
TYPES ty_orders TYPE STANDARD TABLE OF ty_order WITH DEFAULT KEY.

* 選擇畫面：六組可複選的查詢條件
SELECT-OPTIONS:
  s_vbeln FOR vbak-vbeln,
  s_audat FOR vbak-audat,
  s_kunnr FOR vbak-kunnr,
  s_auart FOR vbak-auart DEFAULT 'OR',
  s_matnr FOR vbap-matnr,
  s_vkorg FOR vbak-vkorg.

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
           b~matnr
           b~kwmeng
           b~vrkme

      INTO TABLE rt_orders

      FROM vbak AS a

      INNER JOIN vbap AS b
        ON a~vbeln = b~vbeln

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
      IMPORTING io_alv TYPE REF TO cl_salv_table.
ENDCLASS.

CLASS lcl_alv IMPLEMENTATION.
  METHOD display.
    DATA lo_alv TYPE REF TO cl_salv_table.
    cl_salv_table=>factory(
      IMPORTING r_salv_table = lo_alv
      CHANGING  t_table      = ct_orders ).
    configure( io_alv = lo_alv ).
    lo_alv->display( ).
  ENDMETHOD.

  METHOD configure.
    DATA: lo_functions TYPE REF TO cl_salv_functions_list,
          lo_columns   TYPE REF TO cl_salv_columns_table,
          lo_settings  TYPE REF TO cl_salv_display_settings.

    lo_functions = io_alv->get_functions( ).
    lo_functions->set_all( abap_true ).
    lo_columns = io_alv->get_columns( ).
    lo_columns->set_optimize( abap_true ).
    lo_settings = io_alv->get_display_settings( ).
    lo_settings->set_list_header( 'List of Sales Orders' ).
    lo_settings->set_striped_pattern( abap_true ).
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
      MESSAGE 'No sales orders found.' TYPE 'I'.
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

START-OF-SELECTION.
  lcl_report=>run( ).
* END OF REPORT ZSD_SALES_ORDER_LIST508_M
