CLASS /z2ui5/cl_tm_demo DEFINITION PUBLIC FINAL CREATE PUBLIC.

  PUBLIC SECTION.
    INTERFACES /z2ui5/if_app.

    TYPES:
      BEGIN OF ty_s_row,
        label TYPE string,
        value TYPE string,
      END OF ty_s_row.
    TYPES ty_t_row TYPE STANDARD TABLE OF ty_s_row WITH DEFAULT KEY.

    DATA rows          TYPE ty_t_row.
    DATA status        TYPE string.
    DATA status_type   TYPE string.
    DATA identity_note TYPE string.

  PROTECTED SECTION.
    DATA client     TYPE REF TO /z2ui5/if_client.
    DATA roundtrips TYPE i.

    METHODS view_display.
    METHODS on_event.
    METHODS model_init.
    METHODS param
      IMPORTING
        name          TYPE string
      RETURNING
        VALUE(result) TYPE string.
    METHODS add_row
      IMPORTING
        label TYPE string
        value TYPE string.

  PRIVATE SECTION.
ENDCLASS.


CLASS /z2ui5/cl_tm_demo IMPLEMENTATION.

  METHOD /z2ui5/if_app~main.

    " The demo of abap2UI5-addons/embed-teams: an abap2UI5 app in a tab of
    " Microsoft Teams. The tab's host page (BSP Z2UI5_TM) initializes TeamsJS,
    " follows the Teams theme with the UI5 theme and hands the app what
    " app.getContext( ) reported as startup parameters teams_host,
    " teams_client, teams_theme, teams_locale, teams_frame, teams_page and
    " teams_upn - all empty outside Teams. The app shows them. They are what
    " the browser reports, for display only: who runs the app is decided by
    " the SAP logon, never by teams_upn.

    me->client = client.
    IF client->check_on_init( ) IS NOT INITIAL.
      model_init( ).
      view_display( ).
    ELSEIF client->check_on_navigated( ) IS NOT INITIAL.
      view_display( ).
    ELSEIF client->check_on_event( ) IS NOT INITIAL.
      on_event( ).
    ENDIF.

  ENDMETHOD.

  METHOD view_display.

    DATA view TYPE REF TO /z2ui5/cl_ui5_view_builder.
    DATA page TYPE REF TO /z2ui5/cl_ui5_view_builder.
    view = /z2ui5/cl_ui5_view_builder=>factory(
        )->ele( n = `View` ns = `mvc`
            )->a( n = `xmlns`        v = `sap.m`
            )->a( n = `xmlns:mvc`    v = `sap.ui.core.mvc`
            )->a( n = `displayBlock` v = `true`
            )->a( n = `height`       v = `100%` ).

    page = view->ele( `Page`
        )->a( n = `title` v = `abap2UI5 in Microsoft Teams` ).

    page->tag( `MessageStrip`
        )->a( n = `id`       v = `teamsStatus`
        )->a( n = `text`     v = client->_bind( status )
        )->a( n = `type`     v = client->_bind( status_type )
        )->a( n = `showIcon` v = `true`
        )->a( n = `class`    v = `sapUiTinyMargin` ).

    page->ele( `List`
        )->a( n = `id`         v = `contextList`
        )->a( n = `headerText` v = `What Teams reports`
        )->a( n = `items`      v = client->_bind( rows )
        )->ele( `items`
            )->tag( `DisplayListItem`
                )->a( n = `label` v = `{LABEL}`
                )->a( n = `value` v = `{VALUE}` ).

    page->tag( `Text`
        )->a( n = `id`    v = `identityNote`
        )->a( n = `text`  v = client->_bind( identity_note )
        )->a( n = `class` v = `sapUiSmallMargin` ).

    page->ele( `FlexBox`
        )->a( n = `wrap`       v = `Wrap`
        )->a( n = `alignItems` v = `Center`
        )->a( n = `class`      v = `sapUiSmallMarginBeginEnd`
        )->ele( `items`
            )->tag( `Button`
                )->a( n = `id`    v = `roundtripButton`
                )->a( n = `text`  v = `Roundtrip`
                )->a( n = `icon`  v = `sap-icon://synchronize`
                )->a( n = `type`  v = `Emphasized`
                )->a( n = `press` v = client->_event( `ROUNDTRIP` ) ).

    client->view_display( view->stringify( ) ).

  ENDMETHOD.

  METHOD on_event.

    IF client->get_event( ) = `ROUNDTRIP`.
      roundtrips = roundtrips + 1.
      status = |Roundtrip { roundtrips } answered by the SAP system|.
      status_type = `Success`.
    ENDIF.

  ENDMETHOD.

  METHOD param.

    " what the host page handed over - not get_start_param( ), which asks the
    " URL first: the teams_* values come from the context, never from the URL
    DATA params TYPE /z2ui5/if_client=>ty_t_name_value.
    DATA temp1 LIKE LINE OF params.
    DATA entry LIKE REF TO temp1.
    params = client->get( )-t_comp_params.
    LOOP AT params REFERENCE INTO entry.
      IF to_lower( entry->n ) = name.
        result = entry->v.
        RETURN.
      ENDIF.
    ENDLOOP.

  ENDMETHOD.

  METHOD add_row.

    DATA temp2 TYPE /z2ui5/cl_tm_demo=>ty_s_row.
    DATA temp1 TYPE /z2ui5/cl_tm_demo=>ty_s_row-value.
    CLEAR temp2.
    temp2-label = label.
    IF value IS INITIAL.
      temp1 = `-`.
    ELSE.
      temp1 = value.
    ENDIF.
    temp2-value = temp1.
    INSERT temp2 INTO TABLE rows.

  ENDMETHOD.

  METHOD model_init.

    DATA host TYPE string.
    host = param( `teams_host` ).
    identity_note = |The Teams user is a hint for display. Who runs this app is decided by the SAP logon: { sy-uname }.|.

    add_row( label = `Host`        value = host ).
    add_row( label = `Client`      value = param( `teams_client` ) ).
    add_row( label = `Theme`       value = param( `teams_theme` ) ).
    add_row( label = `Locale`      value = param( `teams_locale` ) ).
    add_row( label = `Frame`       value = param( `teams_frame` ) ).
    add_row( label = `Tab`         value = param( `teams_page` ) ).
    add_row( label = `Teams user`  value = param( `teams_upn` ) ).

    IF host IS INITIAL.
      status = `Not running in Microsoft Teams - open the app as a tab in Teams.`.
      status_type = `Warning`.
    ELSE.
      status = |Running in { host } ({ param( `teams_client` ) }), Teams theme { param( `teams_theme` ) }|.
      status_type = `Information`.
    ENDIF.

  ENDMETHOD.

ENDCLASS.
