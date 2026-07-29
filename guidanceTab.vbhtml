@ModelType GuidanceTabModel
@Code
    Dim backgroundColor As String
    Dim textColor As String
    Dim strStyle As String
    Dim result_proj As Decimal
End Code

@*to do: PKG_SCREEN_GUIDANCE in UAT zetten*@
@*to do:tabel RE_DECM aanpassen in GTU, UAT en PRD, nl. RE_DECM_COMMITTEE_MEMBER_TYPE_ID verwijderen*@

@Functions
    Public Function GetStyleColor(input As String) As String
        Select Case input
            Case "00" : Return "background-color: mediumseagreen; color: black;"
            Case "01" : Return "background-color: lightgrey; color: black;"
            Case "02" : Return "background-color: orange; color: black;"
            Case "03" : Return "background-color: red; color: white;"
            Case "04" : Return "background-color: black; color: white;"
            Case Else : Return "background-color: blue; color: white;"
        End Select
    End Function
End Functions

<div class="admin-tab-content">
    <div class="container-fluid">
        <form class="admin-form form-horizontal" id="guidanceForm">

            <div>
                @Html.TextBox("txtProjId", Model.PROJ_ID, New With {.[readonly] = "readonly", .style = "background-color: red; width: 50px; display: none;"})
                @Html.TextBox("txtProjStatusId", Model.PROJ_STATUS_ID, New With {.[readonly] = "readonly", .style = "background-color: red; width: 50px; display: none;"})
                @Html.TextBox("txtProjStatusFlowId", Model.PROJ_STATUS_FLOW_ID, New With {.[readonly] = "readonly", .style = "background-color: red; width: 50px; display: none;"})
                @Html.TextBox("txtExpMethod", Model.ASST_EXPERTISE_METHODO_ID, New With {.style = "display: none;"})
                @Html.TextBox("txtCreProject", Model.PRCR_COMMERCIAL_RE_PRJ_ID, New With {.style = "display: none;"})
                @Html.TextBox("txtGoalId", Model.PRCR_GOAL_ID, New With {.style = "display: none;"})
                @Html.TextBox("txtBreyneLaw", Model.PRCR_BREYNE_LAW_SW, New With {.style = "display: none;"})
                @Html.TextBox("txtSwGuidelinesNOK", ViewBag.SwGuidelinesNOK, New With {.style = "display: none;"})
            </div>

            <style>
                /* Reset default margins */
                body {
                    margin: 0;
                    padding: 0;
                }

                .Style_0 {
                    width: 160px;
                }

                .Style_1 {
                    width: 200px;
                }

                .Style_2 {
                    width: 360px;
                }

                .Style_3 {
                    width: 90px;
                    text-align: right;
                }

                .Style_4 {
                    width: 160px;
                    text-align: right;
                }

                .Style_5 {
                    width: 160px;
                    text-align: center;
                }

                .Style_6 {
                    width: 260px;
                }

                .Style_7 {
                    width: 120px;
                    text-align: center;
                }

                .Style_8 {
                    width: 100px;
                }

                .container {
                    display: flex;
                    justify-content: flex-start; /* Align columns to the left */
                    margin: 0; /* No extra margin around container */
                }

                .column {
                    flex: 1;
                    display: flex;
                    flex-direction: column;
                }

                    .column + .column {
                        margin-left: 10px; /* Add spacing only between columns */
                    }

                .admin-card {
                    flex: 1;
                }

                .ui-datepicker {
                    background: #fff !important; /* White background */
                    border: 1px solid #ccc !important;
                }

                .ui-datepicker-header {
                    background: #f0f0f0 !important;
                }

                .ui-datepicker-current-day {
                    background: #F0B2C9 !important;
                }
            </style>

            <div class="container" style="padding-left: 0px;">
                <!--COLUMN 1-->
                <div class="column">
                    <div class="admin-card">
                        <div class="admin-card-body">

                            <!--Block 1-->
                            <table>
                                <tr>
                                    <td>
                                        @Html.TextBox("txtProjId", Model.PROJ_ID, New With {.class = "form-control input-sm Style_0", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtClient", "Client: " & IIf(Model.MADB_CLIENT_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_1", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("txtActorId", Model.MADB_ACTOR_ID, New With {.class = "form-control input-sm Style_0", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @If (Model.MADB_CLIENT_SW = 1) Then
                                            @Html.TextBox("txtWealth", "Wealth: " & IIf(Model.MADB_PRIVATE_WEALTH_ID = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_1", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        Else
                                            @Html.TextBox("txtWealth", "", New With {.class = "form-control input-sm Style_1", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                </tr>
                            </table>
                            <table>
                                <tr>
                                    <td>
                                        @Html.TextBox("txtActorName", Trim(Model.ACTR_NM_FSTNAME & " " & Model.ACTR_NM_NAME1 & " " & Model.ACTR_NM_NAME2), New With {.class = "form-control input-sm Style_2", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                </tr>
                            </table>
                            <table>
                                <tr>
                                    <td>
                                        @Html.TextBox("txtMasterscale", Model.MADB_MASTERSCALE_LBL, New With {.class = "form-control input-sm Style_0", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtMasterscaleDate", Model.MADB_MASTERSCALE_DATE_DT.ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm Style_1", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("txtCreProjectLabel", Model.PRCR_COMMERCIAL_RE_PRJ_LBL, New With {.class = "form-control input-sm Style_0", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCreType", Model.PRCR_RE_TYPE_LBL, New With {.class = "form-control input-sm Style_1", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                </tr>
                            </table>

                            <!--Block 2-->
                            <table style="margin-top: 10px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblCredit", "Total Belfius credit:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCredit", Math.Round(ViewBag.SumBelfiusCredit), New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblCost", "Total cost:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCost", Math.Round(ViewBag.CostToMarket), New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblLTC", "LTC:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Code
                                            Dim result_LTC As Decimal
                                            If ViewBag.CostToMarket = 0 Then
                                                result_LTC = 0
                                            Else
                                                result_LTC = (ViewBag.SumCredit / ViewBag.CostToMarket) * 100
                                            End If
                                        End Code
                                        @Html.TextBox("txtLTC", result_LTC, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber", .tag3 = "MyPct"})
                                    </td>
                                </tr>
                            </table>

                            <!--Block Collaterals-->
                            <table style="margin-top: 10px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblCollaterals", "Collaterals", New With {.class = "form-control input-sm Style_5", .readonly = "readonly", .style = "font-weight: bold;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("lblValue", "Value:", New With {.class = "form-control input-sm Style_5", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("lblOutstanding", "Outstanding:", New With {.class = "form-control input-sm Style_5", .readonly = "readonly"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblColl1", Model.CLTL_PROJECT_COLLATERAL_LBL_1, New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollVal1", Model.CLTL_MARKET_VALUE_AM_1, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollOut1", Model.CLTL_OUTSTANDING_AM_1, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblColl2", "RE Collateral 2:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollVal2", Model.CLTL_MARKET_VALUE_AM_2, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollOut2", Model.CLTL_OUTSTANDING_AM_2, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblColl3", "RE Collateral 3:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollVal3", Model.CLTL_MARKET_VALUE_AM_3, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtCollOut3", Model.CLTL_OUTSTANDING_AM_3, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblOtherColl", "Other collateral:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtOtherCollVal", Model.CLOT_OTHER_COLLATERAL_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblAllColl", "All collaterals:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @If (Model.CLTL_PROJECT_COLLATERAL_ID_1 = 1) Then
                                            @Html.TextBox("txtAllCollVal", Model.CLTL_MARKET_VALUE_AM_2 + Model.CLTL_MARKET_VALUE_AM_3 + Model.CLOT_OTHER_COLLATERAL_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        Else
                                            @Html.TextBox("txtAllCollVal", Model.CLTL_MARKET_VALUE_AM_1 + Model.CLTL_MARKET_VALUE_AM_2 + Model.CLTL_MARKET_VALUE_AM_3 + Model.CLOT_OTHER_COLLATERAL_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        End If
                                    </td>
                                    <td>
                                        @Html.TextBox("txtAllCollOut", Model.CLTL_OUTSTANDING_AM_1 + Model.CLTL_OUTSTANDING_AM_2 + Model.CLTL_OUTSTANDING_AM_3, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblRealEst", "Other real estate:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtRealEstVal", Model.GUID_OTHER_REAL_ESTATE_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtRealEstOut", Model.GUID_OTHER_REAL_ESTATE_OUTSTANDING_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                            </table>

                            <!--Block Yield info-->
                            <!-- Only if CRE PROJECT is 'YIELD PROPERTY' (1) then part 'Yield info' visible -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                @<table style="margin-top: 10px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblYieldInfo", "Yield info", New With {.class = "form-control input-sm Style_5", .readonly = "readonly", .style = "font-weight: bold;"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblRental", "Rental income:", New With {.class = "form-control input-sm Style_5", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblCredit", "Credit charges:", New With {.class = "form-control input-sm Style_5", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblDSCR", "DSCR:", New With {.class = "form-control input-sm Style_3", .readonly = "readonly", .style = "text-align: center;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProject", "Project:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtProjRental", Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtProjCredit", Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM) = 0 Then
                                                    result_proj = 0
                                                Else
                                                    result_proj = (Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM / (Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM)) * 100
                                                End If
                                            End Code
                                            @Html.TextBox("txtProjDSCR", result_proj, New With {.class = "form-control input-sm Style_3", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber", .tag3 = "MyPct"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblExisting", "Existing:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtExRental", Model.GUID_RENTAL_INCOMES_EXISTING_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onblur = "calculateYieldInfo()", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtExCredit", Model.GUID_CREDIT_CHARGES_EXISTING_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onblur = "calculateYieldInfo()", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim result_ex As Decimal
                                                If Model.GUID_CREDIT_CHARGES_EXISTING_AM = 0 Then
                                                    result_ex = 0
                                                Else
                                                    result_ex = (Model.GUID_RENTAL_INCOMES_EXISTING_AM / Model.GUID_CREDIT_CHARGES_EXISTING_AM) * 100
                                                End If
                                            End Code
                                            @Html.TextBox("txtExDSCR", result_ex, New With {.class = "form-control input-sm Style_3", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber", .tag3 = "MyPct"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblTotalYI", "Total:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtTotalRental", Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM + Model.GUID_RENTAL_INCOMES_EXISTING_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtTotalCredit", Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM + Model.GUID_CREDIT_CHARGES_EXISTING_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim result_total As Decimal
                                                If (Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM + Model.GUID_CREDIT_CHARGES_EXISTING_AM) = 0 Then
                                                    result_total = 0
                                                Else
                                                    result_total = ((Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM + Model.GUID_RENTAL_INCOMES_EXISTING_AM) / (Model.CROI_CREDIT_CHARGE_CAPITAL_AM + Model.CROI_CREDIT_CHARGE_INTEREST_AM + Model.GUID_CREDIT_CHARGES_EXISTING_AM)) * 100
                                                End If
                                            End Code
                                            @Html.TextBox("txtTotalDSCR", result_total, New With {.class = "form-control input-sm Style_3", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber", .tag3 = "MyPct"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblEBITDA", "EBITDA:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtEBITDA", Model.GUID_EBIDTA_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onblur = "calculateYieldInfo()", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblTotalEBITDA", "EBITDA + Total rental:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtTotalEBITDA", Math.Round(Model.GUID_EBIDTA_AM + Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM + Model.GUID_RENTAL_INCOMES_EXISTING_AM - Model.CROI_CREDIT_CHARGE_CAPITAL_AM - Model.CROI_CREDIT_CHARGE_INTEREST_AM - Model.GUID_CREDIT_CHARGES_EXISTING_AM), New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblOccupancyRate", "Occupancy rate:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim result_occupancy As Decimal
                                                If (Model.ASST_SURFACE_AM = 0) Then
                                                    result_occupancy = 0
                                                Else
                                                    result_occupancy = (Model.ASST_SURFACE_RENTED_AM / Model.ASST_SURFACE_AM) * 100
                                                End If
                                            End Code
                                            @Html.TextBox("txtOccupancyRate", result_occupancy, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber", .tag3 = "MyPct"})
                                        </td>
                                    </tr>
                                </table>
                            Else
                                @<input type="hidden" id="txtExRental" value="0" />
                                @<input type="hidden" id="txtExCredit" value="0" />
                                @<input type="hidden" id="txtEBITDA" value="0" />
                                @<input type="hidden" id="txtProjDSCR" value="0" />
                                @<input type="hidden" id="txtExDSCR" value="0" />
                                @<input type="hidden" id="txtTotalDSCR" value="0" />
                            End if

                            <script>
                                function calculateYieldInfo() {

                                    var txtProjRental = document.getElementById("txtProjRental").value;
                                    var txtProjCredit = document.getElementById("txtProjCredit").value;
                                    var txtExRental = document.getElementById("txtExRental").value;
                                    var txtExCredit = document.getElementById("txtExCredit").value;
                                    var txtEBITDA = document.getElementById("txtEBITDA").value;

                                    txtProjRental = txtProjRental.replace(/\./g, ''); // Replace all dots with nothing
                                    txtProjRental = txtProjRental.replace(/\,/g, '.'); // Replace all commas with dots

                                    txtProjCredit = txtProjCredit.replace(/\./g, ''); // Replace all dots with nothing
                                    txtProjCredit = txtProjCredit.replace(/\,/g, '.'); // Replace all commas with dots

                                    txtExRental = txtExRental.replace(/\./g, ''); // Replace all dots with nothing
                                    txtExRental = txtExRental.replace(/\,/g, '.'); // Replace all commas with dots

                                    txtExCredit = txtExCredit.replace(/\./g, ''); // Replace all dots with nothing
                                    txtExCredit = txtExCredit.replace(/\,/g, '.'); // Replace all commas with dots

                                    txtEBITDA = txtEBITDA.replace(/\./g, ''); // Replace all dots with nothing
                                    txtEBITDA = txtEBITDA.replace(/\,/g, '.'); // Replace all commas with dots

                                    if (parseFloat(txtExCredit) === 0) {
                                        result_ex = 0;
                                    } else {
                                        result_ex = (parseFloat(txtExRental) / parseFloat(txtExCredit)) * 100;
                                    }
                                    document.getElementById("txtExDSCR").value = parseFloat(result_ex).toFixed(2).replace('.', ',') + " %"

                                    txtTotalRental = parseFloat(txtProjRental) + parseFloat(txtExRental)
                                    document.getElementById("txtTotalRental").value = parseFloat(txtTotalRental)

                                    txtTotalCredit = parseFloat(txtProjCredit) + parseFloat(txtExCredit)
                                    document.getElementById("txtTotalCredit").value = parseFloat(txtTotalCredit)

                                    if (parseFloat(txtTotalCredit) === 0) {
                                        result_total = 0;
                                    } else {
                                        result_total = (parseFloat(txtTotalRental) / parseFloat(txtTotalCredit)) * 100;
                                    }
                                    document.getElementById("txtTotalDSCR").value = parseFloat(result_total).toFixed(2).replace('.', ',') + " %"

                                    txtTotalEBITDA = Math.round(parseFloat(txtEBITDA) + parseFloat(txtTotalRental) - parseFloat(txtTotalCredit));
                                    document.getElementById("txtTotalEBITDA").value = txtTotalEBITDA;
                                }
                            </script>

                            <!--Block Dvlp/Promotion info-->
                            <!-- Only if CRE PROJECT is 'PROPERTY PROMOTION' (2) or 'DEVELOPMENT' (3) then part 'Dvlp/Promotion info' visible -->
                            @if (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) then
                                @<table style="margin-top: 10px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblDvlpPromInfo", "Dvlp/Promotion info", New With {.class = "form-control input-sm Style_5", .readonly = "readonly", .style = "font-weight: bold;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProjRisk", "Maximum project risk:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtProjRisk", Model.GUID_MAX_PRJ_RISK_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProjCost", "Project cost / m²:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim result_cost As Decimal
                                                If Model.ASST_SURFACE_AM = 0 Then
                                                    result_cost = 0
                                                Else
                                                    result_cost = Math.Round((Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM) / Model.ASST_SURFACE_AM)
                                                End If
                                            End Code
                                            @Html.TextBox("txtProjCost", result_cost, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProjPrice", "Project sales price / m²:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim result_price As Decimal
                                                If Model.ASST_SURFACE_AM = 0 Then
                                                    result_price = 0
                                                Else
                                                    result_price = Math.Round(Model.ASST_TOTAL_EXPECTED_SALES_PRICE_AM / Model.ASST_SURFACE_AM)
                                                End If
                                            End Code
                                            @Html.TextBox("txtProjPrice", result_price, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblNbrUnits", "Number of main units:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtNbrUnits", Model.ASST_MAIN_UNITS_AM, New With {.class = "form-control input-sm Style_4", .readonly = "readonly", .style = "background-color: lightgrey;", .tag = "MyNumber"})
                                        </td>
                                    </tr>
                                </table>
                            Else
                                @<input type="hidden" id="txtProjRisk" value="0" />
                            End If

                            <!--Sponsor info-->
                            <table style="margin-top: 10px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblSponsorInfo", "Sponsor info", New With {.class = "form-control input-sm Style_5", .readonly = "readonly", .style = "font-weight: bold;"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblNetAssets", "Net assets:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtNetAssets", Model.SPNS_NET_ASSETS_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblIncome", "Secured income:", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtIncome", Model.SPNS_SECURED_INCOME_AM, New With {.class = "form-control input-sm Style_4", .type = "text", .pattern = "\d{0,9}", .title = "Please enter a whole number with up to 9 digits", .onfocus = "unFormatThisNumber(this)", .onkeypress = "return (event.charCode >= 48 && event.charCode <= 57) || event.charCode == 8", .oninput = "if (this.value.length > 9) this.value = this.value.slice(0, 9);", .onchange = "if (this.value === '') this.value = '0'; swChange = true;", .tag = "MyNumber"})
                                    </td>
                                </tr>
                            </table>
                            <table style="margin-top: 10px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblProjExperience", "Client project experience", New With {.class = "form-control input-sm Style_0", .readonly = "readonly"})
                                    </td>
                                    <td>
                                        @Html.DropDownList("DropDownProjExperience", CType(ViewBag.SelectProjExperience, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm Style_0", .onchange = "swChange = true;"})
                                    </td>
                                </tr>
                            </table>

                        </div>
                    </div>
                </div>

                <!--COLUMN 2-->
                <div class="column">
                    <div class="admin-card">
                        <div class="admin-card-body">

                            <!--Title-->
                            <table style="margin-left: 23px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblProjectTitle", "Project", New With {.class = "form-control input-sm", .readonly = "readonly", .style = "font-weight: bold; width: 500px;"})
                                    </td>
                                </tr>
                            </table>

                            <!--Subtitles-->
                            <table style="margin-left: 23px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblStatus", "Status", New With {.class = "form-control input-sm", .readonly = "readonly", .style = "font-weight: bold; width: 380px;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtStatusLabel", If(ViewBag.SelectStatus IsNot Nothing, CType(ViewBag.SelectStatus, SelectList).FirstOrDefault(Function(x) x.Value = CType(ViewBag.SelectStatus, SelectList).SelectedValue)?.Text, Nothing), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                            @Html.TextBox("txtStatusLabel_1", If(ViewBag.SelectStatus_1 IsNot Nothing, CType(ViewBag.SelectStatus_1, SelectList).FirstOrDefault(Function(x) x.Value = CType(ViewBag.SelectStatus_1, SelectList).SelectedValue)?.Text, Nothing), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                            @Html.TextBox("txtStatusLabel_2", If(ViewBag.SelectStatus_2 IsNot Nothing, CType(ViewBag.SelectStatus_2, SelectList).FirstOrDefault(Function(x) x.Value = CType(ViewBag.SelectStatus_2, SelectList).SelectedValue)?.Text, Nothing), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                            @Html.TextBox("txtStatusLabel_3", If(ViewBag.SelectStatus_3 IsNot Nothing, CType(ViewBag.SelectStatus_3, SelectList).FirstOrDefault(Function(x) x.Value = CType(ViewBag.SelectStatus_3, SelectList).SelectedValue)?.Text, Nothing), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                </tr>
                                <tr>
                                    <td>
                                        @Html.TextBox("lblStatusDate", "Status date", New With {.class = "form-control input-sm", .readonly = "readonly", .style = "font-weight: bold; width: 380px;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtStatusDate", CType(Model.PROJ_STATUS_DATE, DateTime).ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                            @Html.TextBox("txtStatusDate_1", CType(Model.PROJ_STATUS_DATE_1, DateTime).ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                            @Html.TextBox("txtStatusDate_2", CType(Model.PROJ_STATUS_DATE_2, DateTime).ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                            @Html.TextBox("txtStatusDate_3", CType(Model.PROJ_STATUS_DATE_3, DateTime).ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                </tr>
                            </table>
                            <table style="margin-left: 23px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblIndicator", "Indicator", New With {.class = "form-control input-sm", .readonly = "readonly", .style = "font-weight: bold; width: 260px;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("lblGuidelines", "CRE Guidelines", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "font-weight: bold;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("txtProjId", Model.PROJ_ID, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                            @Html.TextBox("txtProjId_1", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_1.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                            @Html.TextBox("txtProjId_2", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_2.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                            @Html.TextBox("txtProjId_3", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_3.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                </tr>
                            </table>

                            <!--common-->
                            <table>
                                <tr>
                                    <td style="writing-mode: vertical-lr; transform: rotate(180deg); background-color: gray; color: white; text-align: center; vertical-align: middle; height: 20px; border: 2px solid white;">@Html.Label("common")</td>
                                    <td>
                                        <table>
                                            <tr>
                                                <td>
                                                    @Html.TextBox("lblLicense", "License issued", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                </td>
                                                <td>
                                                    @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                </td>
                                                <td>
                                                    @Code
                                                        Dim result_LTV As Decimal
                                                        If Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_PROJ = 0 Then
                                                            If Model.SUM_CLTL_MARKET_VALUE_AM_PROJ = 0 Then
                                                                result_LTV = 0
                                                            Else
                                                                result_LTV = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_AM_PROJ) * 100
                                                            End If
                                                        Else
                                                            result_LTV = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_PROJ) * 100
                                                        End If

                                                        If Model.MADB_CLIENT_SW = 0 Then
                                                            If Model.PRCR_ENVIRONMENT_PERMIT_SW = 1 Then
                                                                If Model.PRCR_RE_TYPE_ID <> 5 Then                  '<> 5 = Building lots
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If result_LTV <= 70 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            Else
                                                                If Math.Min(result_LTV, result_LTC) <= 50 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    backgroundColor = "black"
                                                                    textColor = "white"
                                                                End If
                                                            End If
                                                        Else
                                                            If Model.PRCR_ENVIRONMENT_PERMIT_SW = 1 Then
                                                                If Model.PRCR_RE_TYPE_ID <> 5 Then                  '<> 5 = Building lots
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If result_LTV <= 70 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                            If ((result_LTV <= 80) And (Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1)) Or ((result_LTV <= 80) And (Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0)) Then
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        Else
                                                                            If result_LTV > 75 Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            Else
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            Else
                                                                If Math.Min(result_LTV, result_LTC) <= 50 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Math.Min(result_LTV, result_LTC) <= 60 Then
                                                                        backgroundColor = "orange"
                                                                        textColor = "black"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                        If (Model.MADB_PRIVATE_WEALTH_ID = 1) And (Math.Min(result_LTV, result_LTC) <= 70) And (((Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_1 = 1 Or Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1)) Or ((Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0))) Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If
                                                        End If

                                                        strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                    End Code
                                                    @Html.TextBox("txtLicense", If(Model.PRCR_ENVIRONMENT_PERMIT_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                        @Html.TextBox("txtLicense_1", If(Model.CRGU_LICENSE_ISSUED_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LICENSE_ISSUED_ID_1)})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                        @Html.TextBox("txtLicense_2", If(Model.CRGU_LICENSE_ISSUED_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LICENSE_ISSUED_ID_2)})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                        @Html.TextBox("txtLicense_3", If(Model.CRGU_LICENSE_ISSUED_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LICENSE_ISSUED_ID_3)})
                                                    End If
                                                </td>
                                            </tr>
                                            <tr>
                                                <td>
                                                    @Html.TextBox("lblLTV", "LTV Project", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                </td>
                                                <td>
                                                    @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then    '1 = Yield property
                                                        @Html.TextBox("lbl70", "<= 70%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    ElseIf (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) Then    '2 = Property promotion, 3 = Development
                                                        If (Model.PRCR_RE_TYPE_ID = 4 Or Model.PRCR_RE_TYPE_ID = 8) Then    '4 = Hotel, 8 = Leisure
                                                            @Html.TextBox("lbl60", "<= 60%", New With {.class = "form-control input-sm Style_7", .readonly = "ReadOnly", .style = "background-color: lightgrey;"})
                                                        Else
                                                            @Html.TextBox("lbl75", "<= 75%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        End If
                                                    End If
                                                </td>
                                                <td>
                                                    @Code
                                                        If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then    '1 = Yield property

                                                            If (Model.PRCR_RE_TYPE_ID <> 4 And Model.PRCR_RE_TYPE_ID <> 8) Then 'not 4 = Hotel and not 8 = Leisure

                                                                If result_LTV <= 70 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                            If result_LTV > 100 Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            Else
                                                                                backgroundColor = "blue"
                                                                                textColor = "white"
                                                                                If (Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1) Then
                                                                                    backgroundColor = "orange"
                                                                                    textColor = "black"
                                                                                End If
                                                                                If (Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0) Then
                                                                                    backgroundColor = "orange"
                                                                                    textColor = "black"
                                                                                End If
                                                                            End If
                                                                        Else
                                                                            If result_LTV > 80 Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            Else
                                                                                If result_proj < 110 Then
                                                                                    backgroundColor = "red"
                                                                                    textColor = "white"
                                                                                Else
                                                                                    backgroundColor = "orange"
                                                                                    textColor = "black"
                                                                                End If
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If

                                                            Else                                                                '4 = Hotel, 8 = Leisure

                                                                If result_LTV <= 60 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                End If

                                                            End If

                                                        ElseIf (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) Then    '2 = Property promotion, 3 = Development

                                                            If (Model.PRCR_RE_TYPE_ID = 4 Or Model.PRCR_RE_TYPE_ID = 8) Then    '4 = Hotel, 8 = Leisure
                                                                If result_LTV <= 60 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            Else
                                                                If result_LTV <= 75 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If result_LTV <= 85 Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            If (Model.MADB_PRIVATE_WEALTH_ID = 1) And (((Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1)) Or ((Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0))) Then
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If
                                                        End If

                                                        strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                    End Code
                                                    @Html.TextBox("txtLTV", result_LTV, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci", .tag3 = "MyPct"})
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                        @Html.TextBox("txtLTV_1", Model.CRGU_LTV_PROJECT_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTV_PROJECT_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                        @Html.TextBox("txtLTV_2", Model.CRGU_LTV_PROJECT_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTV_PROJECT_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                        @Html.TextBox("txtLTV_3", Model.CRGU_LTV_PROJECT_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTV_PROJECT_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                    End If
                                                </td>
                                            </tr>
                                            <tr>
                                                <td>
                                                    @Html.TextBox("lblLocation", "Location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                </td>
                                                <td>
                                                    @Html.TextBox("lblBelLux", "Belgium / Lux", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                </td>
                                                <td>
                                                    @Code
                                                        Select Case Model.ASST_LOCATION_ID
                                                            Case 1, 2                               '1 = Belgium, 2 = Luxembourg
                                                                backgroundColor = "MediumSeaGreen"
                                                                textColor = "black"
                                                            Case 3, 4, 5                            '3 = France, 4 = Netherlands, 5 = Abroad
                                                                If Model.MADB_CLIENT_SW = 1 Then
                                                                    If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                        If ((Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_1 = 1 Or Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1)) Or ((Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0)) Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    Else
                                                                        If (Model.ASST_LOCATION_ID = 3 Or Model.ASST_LOCATION_ID = 4) Then
                                                                            If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            ElseIf (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                                                                backgroundColor = "black"
                                                                                textColor = "white"
                                                                            End If
                                                                        ElseIf (Model.ASST_LOCATION_ID = 5) Then
                                                                            backgroundColor = "black"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If

                                                                Else
                                                                    backgroundColor = "black"
                                                                    textColor = "white"
                                                                End If
                                                            Case Else
                                                                backgroundColor = "blue"
                                                                textColor = "white"
                                                        End Select

                                                        strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                    End Code
                                                    @Html.TextBox("txtLocation", Model.ASST_LOCATION_LBL, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                        @Html.TextBox("txtLocation_1", Model.CRGU_LOCATION_NM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LOCATION_ID_1)})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                        @Html.TextBox("txtLocation_2", Model.CRGU_LOCATION_NM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LOCATION_ID_2)})
                                                    End If
                                                </td>
                                                <td>
                                                    @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                        @Html.TextBox("txtLocation_3", Model.CRGU_LOCATION_NM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LOCATION_ID_3)})
                                                    End If
                                                </td>
                                            </tr>
                                            @If Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3 Then
                                                @<tr>
                                                    <td>
                                                        @Html.TextBox("lblBreakEven", "Break-even risk ratio", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_breakeven As Decimal
                                                            If Model.ASST_TOTAL_EXPECTED_SALES_PRICE_AM = 0 Then
                                                                result_breakeven = 0
                                                            Else
                                                                result_breakeven = ((ViewBag.CostToMarket - (Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM) - (Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_SIGNED_PRESALES_AM)) / (Model.ASST_TOTAL_EXPECTED_SALES_PRICE_AM)) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtBreakeven", result_breakeven, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                </tr>
                                            End If
                                        </table>
                                    </td>
                                </tr>
                            </table>

                            <!--yield-->
                            <!-- Only if CRE PROJECT is 'YIELD PROPERTY' (1) then part 'yield' visible -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                @<table>
                                    <tr>
                                        <td style="writing-mode: vertical-lr; transform: rotate(180deg); background-color: gray; color: white; text-align: center; vertical-align: middle; height: 20px; border: 2px solid white;">@Html.Label("yield")</td>
                                        <td>
                                            <table>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblLTR", "LTR", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lbl10", "<= 10", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_LTR As Decimal
                                                            If Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM = 0 Then
                                                                result_LTR = 0
                                                            Else
                                                                result_LTR = ViewBag.SumBelfiusCredit / Model.ASST_YEARLY_ESTIMATED_RENTAL_INCOME_AM
                                                            End If

                                                            If result_LTR <= 10 Then
                                                                backgroundColor = "MediumSeaGreen"
                                                                textColor = "black"
                                                            Else
                                                                If Model.MADB_CLIENT_SW = 0 Then
                                                                    backgroundColor = "black"
                                                                    textColor = "white"
                                                                Else
                                                                    If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                        If result_LTR > 15 Then
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        Else
                                                                            If result_proj < 100 Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            Else
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            End If
                                                                        End If
                                                                    Else
                                                                        If result_LTR > 12 Then
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        Else
                                                                            If result_proj < 110 Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            Else
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtLTR", result_LTR, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtLTR_1", Model.CRGU_LTR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTR_ID_1), .tag = "MyNumber"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtLTR_2", Model.CRGU_LTR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTR_ID_2), .tag = "MyNumber"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtLTR_3", Model.CRGU_LTR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LTR_ID_3), .tag = "MyNumber"})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblBullet", "Bullet (max. 60 months)", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblNo", "No", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            backgroundColor = "blue"
                                                            textColor = "white"
                                                            If ViewBag.SwCreditTypeBullet = 1 Then          'Bullet
                                                                If Model.MADB_CLIENT_SW = 0 Then
                                                                    backgroundColor = "black"
                                                                    textColor = "white"
                                                                Else
                                                                    If ViewBag.CreditHighestDurationBullet <= 60 And result_LTV <= 55 Then
                                                                        backgroundColor = "orange"
                                                                        textColor = "black"
                                                                    Else
                                                                        If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                            If (ViewBag.CreditHighestDurationBullet <= 60) And (result_LTV <= 80) And (((Model.PRCR_RE_AS_COLLATERALS_NR > 1) And (Model.CLTL_COUNTRY_ID_1 = 1 Or Model.CLTL_COUNTRY_ID_2 = 1 Or Model.CLTL_COUNTRY_ID_3 = 1)) Or ((Model.PRCR_OTHER_PROPOSED_COLLATERALS_SW = 1) And (Model.CLOT_SECURITIES_ACCOUNTS_AM > 0))) Then
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        Else
                                                                            If (ViewBag.CreditHighestDurationBullet <= 60 And result_LTV > 55) Or (ViewBag.CreditHighestDurationBullet > 60) Then
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            Else                                            'No bulllet
                                                                backgroundColor = "MediumSeaGreen"
                                                                textColor = "black"
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtBullet", If(ViewBag.SwCreditTypeBullet = 1 And ViewBag.CreditHighestDurationBullet > 60, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtBullet_1", If(Model.CRGU_BULLET_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_BULLET_ID_1)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtBullet_2", If(Model.CRGU_BULLET_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_BULLET_ID_2)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtBullet_3", If(Model.CRGU_BULLET_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_BULLET_ID_3)})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblCommerc", "Commercialisation & continuity project", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            If (Model.PRCR_RE_TYPE_ID <> 7) Then                '<> Residential or mix
                                                                If Model.CROI_COMM_CONTINU_PRJ_SW = 1 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            Else                                                '= Residential or mix
                                                                If Model.MADB_CLIENT_SW = 0 Then
                                                                    If Model.ASST_MAIN_UNITS_AM <= 10 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        If Model.CROI_COMM_CONTINU_PRJ_SW = 1 Then
                                                                            backgroundColor = "MediumSeaGreen"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "black"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                Else
                                                                    If Model.ASST_MAIN_UNITS_AM <= 10 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        If Model.CROI_COMM_CONTINU_PRJ_SW = 1 Then
                                                                            backgroundColor = "MediumSeaGreen"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtCommerc", If(Model.CROI_COMM_CONTINU_PRJ_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtCommerc_1", If(Model.CRGU_COMM_CONT_PROJECT_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMM_CONT_PROJECT_ID_1)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtCommerc_2", If(Model.CRGU_COMM_CONT_PROJECT_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMM_CONT_PROJECT_ID_2)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtCommerc_3", If(Model.CRGU_COMM_CONT_PROJECT_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMM_CONT_PROJECT_ID_3)})
                                                        End If
                                                    </td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!--info-->
                            <!-- Only if CRE PROJECT is 'YIELD PROPERTY' (1) then part 'info' visible -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                @<table>
                                    <tr>
                                        <td style="writing-mode: vertical-lr; transform: rotate(180deg); background-color: gray; color: white; text-align: center; vertical-align: middle; height: 20px; border: 2px solid white;">@Html.Label("info")</td>
                                        <td>
                                            <table>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblOwnFunds", "Own funds", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_ownfunds As Decimal
                                                            If Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM = 0 Then
                                                                result_ownfunds = 0
                                                            Else
                                                                result_ownfunds = ((Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM) / (Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM)) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtOwnFunds", result_ownfunds, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtOwnFunds_1", Model.CRGU_OWN_FUNDS_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtOwnFunds_2", Model.CRGU_OWN_FUNDS_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtOwnFunds_3", Model.CRGU_OWN_FUNDS_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblDuration", "Duration", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("txtDuration", ViewBag.CreditHighestDurationNoBullet, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtDuration_1", Model.CRGU_DURATION_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_1)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtDuration_2", Model.CRGU_DURATION_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_2)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtDuration_3", Model.CRGU_DURATION_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_3)})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblLTVExtended", "LTV Extended", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_LTVExt As Decimal
                                                            If Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_EXT = 0 Then
                                                                If Model.SUM_CLTL_MARKET_VALUE_AM_EXT = 0 Then
                                                                    result_LTVExt = 0
                                                                Else
                                                                    result_LTVExt = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_AM_EXT) * 100
                                                                End If
                                                            Else
                                                                result_LTVExt = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_EXT) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtLTVExtended", result_LTVExt, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblLTVGlobal", "LTV Global", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_LTVGlob As Decimal
                                                            If Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_GLOB = 0 Then
                                                                If Model.SUM_CLTL_MARKET_VALUE_AM_GLOB = 0 Then
                                                                    result_LTVGlob = 0
                                                                Else
                                                                    result_LTVGlob = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_AM_GLOB) * 100
                                                                End If
                                                            Else
                                                                result_LTVGlob = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_GLOB) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtLTVGlobal", result_LTVGlob, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                </table>
                                                            Else
                                @<input type="hidden" id="txtOwnFunds" value="0" />
                            End If

                            <!--dvlp/promo-->
                            <!-- Only if CRE PROJECT is 'PROPERTY PROMOTION' (2) or 'DEVELOPMENT' (3) then part 'dvlp/promo' visible -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) Then
                                @<table>
                                    <tr>
                                        <td style="writing-mode: vertical-lr; transform: rotate(180deg); background-color: gray; color: white; text-align: center; vertical-align: middle; height: 20px; border: 2px solid white;">@Html.Label("dvlp/promo")</td>
                                        <td>
                                            <table>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblOwnPre", "Own funds + Presales", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 3 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 3 = Senior housing / Service flats, 6 = Retail
                                                            @Html.TextBox("lbl80", ">= 80%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        Else
                                                            @Html.TextBox("lbl40", ">= 40%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_ownfund As Decimal
                                                            Dim result_presales As Decimal
                                                            Dim result_ownpre As Decimal
                                                            If Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_SIGNED_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM = 0 Then
                                                                result_ownfund = 0
                                                                result_presales = 0
                                                            Else
                                                                result_ownfund = ((Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM) / (Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_SIGNED_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM)) * 100
                                                                result_presales = ((Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_SIGNED_PRESALES_AM) / (Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_SIGNED_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM)) * 100
                                                            End If
                                                            result_ownpre = result_ownfund + result_presales

                                                            If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 6 = Retail
                                                                If result_ownpre >= 80 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                            If result_ownpre >= 50 Then
                                                                                backgroundColor = "MediumSeaGreen"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                End If
                                                            ElseIf (Model.PRCR_RE_TYPE_ID = 3) Then                             '3 = Senior housing/Service flats
                                                                If result_ownpre < 80 Then
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                Else
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                End If
                                                            Else                                                                'else
                                                                If result_ownpre >= 40 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                            If result_ownpre >= 20 Then
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        Else
                                                                            If result_ownpre >= 30 Then
                                                                                backgroundColor = "orange"
                                                                                textColor = "black"
                                                                            Else
                                                                                backgroundColor = "red"
                                                                                textColor = "white"
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtOwnPre", result_ownpre, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci", .tag3 = "MyPct"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtOwnPre_1", Model.CRGU_OWN_FUNDS_PRESALES_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_PRESALES_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtOwnPre_2", Model.CRGU_OWN_FUNDS_PRESALES_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_PRESALES_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtOwnPre_3", Model.CRGU_OWN_FUNDS_PRESALES_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_PRESALES_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblOwnFund", "Own funds", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 3 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 3 = Senior housing / Service flats, 6 = Retail
                                                            @Html.TextBox("lbl30", ">= 30%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        Else
                                                            @Html.TextBox("lbl15", ">= 15%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @Code
                                                            If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 6 = Retail
                                                                If Model.MADB_CLIENT_SW = 1 Then
                                                                    If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                        If result_ownfund >= 20 Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    Else
                                                                        If result_ownfund >= 30 Then
                                                                            backgroundColor = "MediumSeaGreen"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                Else
                                                                    If result_ownfund >= 30 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            ElseIf (Model.PRCR_RE_TYPE_ID = 3) Then                             '3 = Senior housing/Service flats
                                                                If result_ownfund >= 30 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            Else
                                                                backgroundColor = "lightgray"
                                                                textColor = "black"
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtOwnFund", result_ownfund, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci", .tag3 = "MyPct"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtOwnFund_1", Model.CRGU_OWN_FUNDS_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtOwnFund_2", Model.CRGU_OWN_FUNDS_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtOwnFund_3", Model.CRGU_OWN_FUNDS_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_OWN_FUNDS_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblPresales", "Presales", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 3 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 3 = Senior housing/Service flats, 6 = Retail
                                                            @Html.TextBox("lbl50", ">= 50%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        Else
                                                            @Html.TextBox("lbl15", ">= 15%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @Code
                                                            If (Model.PRCR_RE_TYPE_ID = 2 Or Model.PRCR_RE_TYPE_ID = 6) Then    '2 = Logistic, 6 = Retail
                                                                If Model.MADB_CLIENT_SW = 0 Then
                                                                    If result_presales >= 50 Then
                                                                        backgroundColor = "MediumSeaGreen"
                                                                        textColor = "black"
                                                                    Else
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    End If
                                                                Else
                                                                    If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                        If result_presales >= 30 Then
                                                                            backgroundColor = "MediumSeaGreen"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    Else
                                                                        If result_presales >= 50 Then
                                                                            backgroundColor = "MediumSeaGreen"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                End If
                                                            ElseIf (Model.PRCR_RE_TYPE_ID = 3) Then                             '3 = Senior housing/Service flats

                                                                If result_presales >= 50 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        backgroundColor = "red"
                                                                        textColor = "white"
                                                                    End If
                                                                End If
                                                            ElseIf (Model.PRCR_RE_TYPE_ID = 7) Then                             '7 = Residential or mix
                                                                If result_presales >= 15 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If result_presales >= 10 Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            If Model.MADB_PRIVATE_WEALTH_ID = 1 Then
                                                                                If Model.ASST_MAIN_UNITS_AM <= 10 And result_ownfund >= 20 Then
                                                                                    backgroundColor = "orange"
                                                                                    textColor = "black"
                                                                                Else
                                                                                    backgroundColor = "red"
                                                                                    textColor = "white"
                                                                                End If
                                                                            Else
                                                                                If Model.ASST_MAIN_UNITS_AM <= 10 And result_ownfund >= 30 Then
                                                                                    backgroundColor = "orange"
                                                                                    textColor = "black"
                                                                                Else
                                                                                    backgroundColor = "red"
                                                                                    textColor = "white"
                                                                                End If
                                                                            End If
                                                                        End If
                                                                    End If
                                                                End If
                                                            Else                                                                'else
                                                                If result_presales >= 15 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If result_presales >= 10 Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                End If
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtPresales", result_presales, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci", .tag3 = "MyPct"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtPresales_1", Model.CRGU_PRESALES_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRESALES_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtPresales_2", Model.CRGU_PRESALES_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRESALES_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtPresales_3", Model.CRGU_PRESALES_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRESALES_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                        End If
                                                    </td>
                                                </tr>
                                                @*<tr>
                                                        <td>
                                                            @Html.TextBox("lblSponsor", "Sponsor contribution", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                        </td>
                                                        <td>
                                                            @Html.TextBox("lbl15", ">= 15%", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                        </td>
                                                        <td>
                                                            @Code
                                                                Dim result_sponsor As Decimal
                                                                If Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM = 0 Then
                                                                    result_sponsor = 0
                                                                Else
                                                                    result_sponsor = (Model.PRFU_SPONSOR_CONTRIBUTION_AM / (Model.PRFU_CLIENT_CONTRIBUTION_AM + Model.PRFU_SPONSOR_CONTRIBUTION_AM + Model.PRFU_DEPOSIT_PRESALES_AM + Model.PRFU_OTHER_AM + Model.PRFU_BELFIUS_CREDITS_TOTAL_AM)) * 100
                                                                End If

                                                                If result_sponsor >= 15 Then
                                                                    backgroundColor = "MediumSeaGreen"
                                                                    textColor = "black"
                                                                Else
                                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                                        backgroundColor = "black"
                                                                        textColor = "white"
                                                                    Else
                                                                        If result_sponsor >= 10 Then
                                                                            backgroundColor = "orange"
                                                                            textColor = "black"
                                                                        Else
                                                                            backgroundColor = "red"
                                                                            textColor = "white"
                                                                        End If
                                                                    End If
                                                                End If

                                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                            End Code
                                                            @Html.TextBox("txtSponsor", result_sponsor, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag = "MyNumber", .tag2 = "deci", .tag3 = "MyPct"})
                                                        </td>
                                                        <td>
                                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                                @Html.TextBox("txtSponsor_1", Model.CRGU_SPONSOR_CONTRIB_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SPONSOR_CONTRIB_ID_1), .tag = "MyNumber", .tag3 = "MyPct"})
                                                            End If
                                                        </td>
                                                        <td>
                                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                                @Html.TextBox("txtSponsor_2", Model.CRGU_SPONSOR_CONTRIB_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SPONSOR_CONTRIB_ID_2), .tag = "MyNumber", .tag3 = "MyPct"})
                                                            End If
                                                        </td>
                                                        <td>
                                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                                @Html.TextBox("txtSponsor_3", Model.CRGU_SPONSOR_CONTRIB_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SPONSOR_CONTRIB_ID_3), .tag = "MyNumber", .tag3 = "MyPct"})
                                                            End If
                                                        </td>
                                                    </tr>*@
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblDuration", "Duration", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lbl36", "36", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            If Model.CRED_1_DURATION_AM <= 36 Then
                                                                backgroundColor = "MediumSeaGreen"
                                                                textColor = "black"
                                                            Else
                                                                If Model.MADB_CLIENT_SW = 0 Then
                                                                    backgroundColor = "black"
                                                                    textColor = "white"
                                                                Else
                                                                    backgroundColor = "orange"
                                                                    textColor = "black"
                                                                End If
                                                            End If

                                                            strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                                        End Code
                                                        @Html.TextBox("txtDuration", Model.CRED_1_DURATION_AM, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                            @Html.TextBox("txtDuration_1", Model.CRGU_DURATION_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_1)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                            @Html.TextBox("txtDuration_2", Model.CRGU_DURATION_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_2)})
                                                        End If
                                                    </td>
                                                    <td>
                                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                            @Html.TextBox("txtDuration_3", Model.CRGU_DURATION_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_ID_3)})
                                                        End If
                                                    </td>
                                                </tr>
                                                                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblLTVExtended", "LTV Extended", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_LTVExt As Decimal
                                                            If Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_EXT = 0 Then
                                                                If Model.SUM_CLTL_MARKET_VALUE_AM_EXT = 0 Then
                                                                    result_LTVExt = 0
                                                                Else
                                                                    result_LTVExt = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_AM_EXT) * 100
                                                                End If
                                                            Else
                                                                result_LTVExt = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_EXT) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtLTVExtended", result_LTVExt, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        @Html.TextBox("lblLTVGlobal", "LTV Global", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                                    </td>
                                                    <td>
                                                        @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                                    </td>
                                                    <td>
                                                        @Code
                                                            Dim result_LTVGlob As Decimal
                                                            If Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_GLOB = 0 Then
                                                                If Model.SUM_CLTL_MARKET_VALUE_AM_GLOB = 0 Then
                                                                    result_LTVGlob = 0
                                                                Else
                                                                    result_LTVGlob = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_AM_GLOB) * 100
                                                                End If
                                                            Else
                                                                result_LTVGlob = (ViewBag.SumBelfiusCredit / Model.SUM_CLTL_MARKET_VALUE_EXPERT_AM_GLOB) * 100
                                                            End If
                                                        End Code
                                                        @Html.TextBox("txtLTVGlobal", result_LTVGlob, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;", .tag = "MyNumber", .tag3 = "MyPct"})
                                                    </td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                </table>
                            Else
                                @<input type="hidden" id="txtOwnPre" value="0" />
                                @<input type="hidden" id="txtOwnFund" value="0" />
                                @<input type="hidden" id="txtPresales" value="0" />
                                @<input type="hidden" id="txtSponsor" value="0" />
                            End If

                            <!-- Specificities - Titles -->
                            <table style="margin-top: 20px; margin-left: 24px;">
                                <tr>
                                    <td>
                                        @Html.TextBox("lblSpecificities", "Specificities", New With {.class = "form-control input-sm", .readonly = "readonly", .style = "font-weight: bold; width: 260px;"})
                                    </td>
                                    <td>
                                        @Html.TextBox("lblGuidelines", "CRE Guidelines", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "font-weight: bold;"})
                                    </td>
                                    <td>
                                        @Code
                                            If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 3) Then
                                                strStyle = "width: 220px; background-color: lightgrey;"
                                            Else
                                                strStyle = "background-color: lightgrey;"
                                            End If
                                        End Code
                                        @Html.TextBox("txtProjId", Model.PROJ_ID, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle})
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                            @Html.TextBox("txtProjId_1", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_1.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                            @Html.TextBox("txtProjId_2", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_2.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                    <td>
                                        @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                            @Html.TextBox("txtProjId_3", Model.PROJ_ID.ToString() + " - R" + Model.PROJ_STATUS_FLOW_ID_3.ToString(), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        End If
                                    </td>
                                </tr>
                            </table>

                            <!-- Specificities - 'YIELD PROPERTY' - 'Office' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 1) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblDuration", "Duration", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl180", "180", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If Model.CRED_1_DURATION_AM <= 180 Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If Model.CRED_1_DURATION_AM <= 240 Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtDurationSpec", Model.CRED_1_DURATION_AM, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtDurationSpec_1", Model.CRGU_DURATION_SPECIFIC_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtDurationSpec_2", Model.CRGU_DURATION_SPECIFIC_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtDurationSpec_3", Model.CRGU_DURATION_SPECIFIC_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCoWork", "Co-working", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblNo", "No", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.PRCR_RE_TYPE_DETAIL_ID <> 2) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtCoWork", If(Model.PRCR_RE_TYPE_DETAIL_ID = 2, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCoWork_1", If(Model.CRGU_COWORKING_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCoWork_2", If(Model.CRGU_COWORKING_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCoWork_3", If(Model.CRGU_COWORKING_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                If (intYear <= 10) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) And (ViewBag.SumBelfiusCredit / (Model.COST_1_AMOUNT_AM + Model.CLOT_OTHER_COLLATERAL_AM) <= 0.5) And (result_LTV <= 75) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProspect", "Enough renting prospect", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_RENTING_PROSPECTS_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) And (ViewBag.SumBelfiusCredit / (Model.COST_1_AMOUNT_AM + Model.CLOT_OTHER_COLLATERAL_AM) <= 0.5) And (result_LTV <= 75) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtProspect", If(Model.CRGU_RENTING_PROSPECTS_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtProspect_1", If(Model.CRGU_RENTING_PROSPECTS_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtProspect_2", If(Model.CRGU_RENTING_PROSPECTS_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtProspect_3", If(Model.CRGU_RENTING_PROSPECTS_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCondition", "Compliant after transformation", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtCondition", If(Model.PRCR_CRE_CONDITION_ID = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCondition_1", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCondition_2", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCondition_3", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End If

                            <!-- Specificities - 'YIELD PROPERTY' - 'Logistic' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 2) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblDuration", "Duration", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl180", "180", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If Model.CRED_1_DURATION_AM <= 180 Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If Model.CRED_1_DURATION_AM <= 240 Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtDurationSpec", Model.CRED_1_DURATION_AM, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtDurationSpec_1", Model.CRGU_DURATION_SPECIFIC_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtDurationSpec_2", Model.CRGU_DURATION_SPECIFIC_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtDurationSpec_3", Model.CRGU_DURATION_SPECIFIC_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCompliant", "Compliant building", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If Model.CRGU_COMPLIANT_BUILDING_SW = 1 Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If Model.PRCR_CRE_CONDITION_ID = 1 Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtCompliant", If(Model.CRGU_COMPLIANT_BUILDING_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCompliant_1", If(Model.CRGU_COMPLIANT_BUILDING_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCompliant_2", If(Model.CRGU_COMPLIANT_BUILDING_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCompliant_3", If(Model.CRGU_COMPLIANT_BUILDING_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                If (intYear <= 10) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCondition", "Compliant after transformation", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtCondition", If(Model.PRCR_CRE_CONDITION_ID = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey; color: black;"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCondition_1", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCondition_2", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCondition_3", If(Model.CRGU_COMPLIANT_AFTER_TRANSF_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End If

                            <!-- Specificities - 'YIELD PROPERTY' - 'Senior housing / Service flats' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 3) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                backgroundColor = "MediumSeaGreen"
                                                textColor = "black"


                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'YIELD PROPERTY' - 'Hotel (4)' & 'Leisure (8)' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 4 Or Model.PRCR_RE_TYPE_ID = 8) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblContinuity", "Continuity of the business model", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_CONTINU_BUSS_MODEL_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtContinuity", If(Model.CRGU_CONTINU_BUSS_MODEL_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtContinuity_1", If(Model.CRGU_CONTINU_BUSS_MODEL_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTINU_BUSS_MODEL_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtContinuity_2", If(Model.CRGU_CONTINU_BUSS_MODEL_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTINU_BUSS_MODEL_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtContinuity_3", If(Model.CRGU_CONTINU_BUSS_MODEL_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTINU_BUSS_MODEL_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblTenancy", "Long term tenancy agreement", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_LT_TENANCY_AGREEMENT_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtTenancy", If(Model.CRGU_LT_TENANCY_AGREEMENT_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtTenancy_1", If(Model.CRGU_LT_TENANCY_AGREEMENT_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LT_TENANCY_AGREEMENT_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtTenancy_2", If(Model.CRGU_LT_TENANCY_AGREEMENT_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LT_TENANCY_AGREEMENT_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtTenancy_3", If(Model.CRGU_LT_TENANCY_AGREEMENT_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_LT_TENANCY_AGREEMENT_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblQuality", "Quality operator", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblGood", "Good", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.ACTR_5_IS_VALID_ACTOR = 1 And Model.ACIR_5_ID_MSALCCC > 0 And Model.ACIR_5_ID_MSALCCC < 13) Or (Model.ACTR_5_IS_VALID_ACTOR <> 1 And Model.ACTR_5_QUALITY_ID = 2) Then       '13 = BB+ (so '< 13' means 'better than BB+' / 2 = Good MSALCCC
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtQuality", If(Model.ACTR_5_IS_VALID_ACTOR = 1, Model.ACIR_5_CO_MSALCCC, Model.ACTR_5_QUALITY_LBL), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtQuality_1", Model.CRGU_QUALITY_OPERATOR_NM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_QUALITY_OPERATOR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtQuality_2", Model.CRGU_QUALITY_OPERATOR_NM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_QUALITY_OPERATOR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtQuality_3", Model.CRGU_QUALITY_OPERATOR_NM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_QUALITY_OPERATOR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End If

                            <!-- Specificities - 'YIELD PROPERTY' - 'Retail' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 6) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblDuration", "Duration", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl180", "180", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If Model.CRED_1_DURATION_AM <= 180 Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtDurationSpec", Model.CRED_1_DURATION_AM, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtDurationSpec_1", Model.CRGU_DURATION_SPECIFIC_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtDurationSpec_2", Model.CRGU_DURATION_SPECIFIC_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtDurationSpec_3", Model.CRGU_DURATION_SPECIFIC_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_DURATION_SPECIFIC_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'YIELD PROPERTY' - 'Residential or mix' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) And (Model.PRCR_RE_TYPE_ID = 7) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                backgroundColor = "MediumSeaGreen"
                                                textColor = "black"

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End If

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Office' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 1) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCoWork", "Co-working", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblNo", "No", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.PRCR_RE_TYPE_DETAIL_ID <> 2) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtCoWork", If(Model.PRCR_RE_TYPE_DETAIL_ID = 2, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCoWork_1", If(Model.CRGU_COWORKING_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCoWork_2", If(Model.CRGU_COWORKING_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCoWork_3", If(Model.CRGU_COWORKING_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COWORKING_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                If (intYear <= 10) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) And (ViewBag.SumBelfiusCredit / (Model.COST_1_AMOUNT_AM + Model.CLOT_OTHER_COLLATERAL_AM) <= 0.5) And (result_LTV <= 75) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblProspect", "Enough renting prospect", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_RENTING_PROSPECTS_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) And (ViewBag.SumBelfiusCredit / (Model.COST_1_AMOUNT_AM + Model.CLOT_OTHER_COLLATERAL_AM) <= 0.5) And (result_LTV <= 75) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtProspect", If(Model.CRGU_RENTING_PROSPECTS_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtProspect_1", If(Model.CRGU_RENTING_PROSPECTS_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtProspect_2", If(Model.CRGU_RENTING_PROSPECTS_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtProspect_3", If(Model.CRGU_RENTING_PROSPECTS_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_RENTING_PROSPECTS_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Logistic' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 2) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblCompliant", "Compliant building", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If Model.CRGU_COMPLIANT_BUILDING_SW = 1 Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If Model.PRCR_CRE_CONDITION_ID = 1 Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtCompliant", If(Model.CRGU_COMPLIANT_BUILDING_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtCompliant_1", If(Model.CRGU_COMPLIANT_BUILDING_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtCompliant_2", If(Model.CRGU_COMPLIANT_BUILDING_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtCompliant_3", If(Model.CRGU_COMPLIANT_BUILDING_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_COMPLIANT_BUILDING_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblReBuildingYear", "(Re)Building year", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lbl10", "<= 10y", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                Dim intYear As Integer
                                                intYear = Now.Year - Model.CRGU_RENOVATION_YEAR

                                                If (intYear <= 10) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If (Model.PRCR_CRE_CONDITION_ID = 1) Then
                                                            backgroundColor = "orange"
                                                            textColor = "black"
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtReBuildingYear", intYear, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_1", Model.CRGU_REBUILDING_YEAR_AM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_2", Model.CRGU_REBUILDING_YEAR_AM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtReBuildingYear_3", Model.CRGU_REBUILDING_YEAR_AM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_REBUILDING_YEAR_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Senior housing / Service flats' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 3) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblStrategy", "Sales strategy", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblHyphen", "-", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                backgroundColor = "MediumSeaGreen"
                                                textColor = "black"

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & "; width: 220px;"
                                            End Code
                                            @Html.TextBox("txtStrategy", Model.CRGU_SALES_STRATEGY_LBL, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtStrategy_1", Model.CRGU_SALES_STRATEGY_NM_1, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SALES_STRATEGY_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtStrategy_2", Model.CRGU_SALES_STRATEGY_NM_2, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SALES_STRATEGY_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtStrategy_3", Model.CRGU_SALES_STRATEGY_NM_3, New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_SALES_STRATEGY_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblFixedExit", "Fixed exit", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_FIXED_EXIT_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & "; width: 220px;"
                                            End Code
                                            @Html.TextBox("txtFixedExit", If(Model.CRGU_FIXED_EXIT_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtFixedExit_1", If(Model.CRGU_FIXED_EXIT_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtFixedExit_2", If(Model.CRGU_FIXED_EXIT_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtFixedExit_3", If(Model.CRGU_FIXED_EXIT_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Hotel (4)' & 'Leisure (8)' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 4 Or Model.PRCR_RE_TYPE_ID = 8) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblFixedExit", "Fixed exit", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_FIXED_EXIT_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtFixedExit", If(Model.CRGU_FIXED_EXIT_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtFixedExit_1", If(Model.CRGU_FIXED_EXIT_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtFixedExit_2", If(Model.CRGU_FIXED_EXIT_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtFixedExit_3", If(Model.CRGU_FIXED_EXIT_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_FIXED_EXIT_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End If

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Building lots' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 5) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblSoils", "Contaminated soils", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblNo", "No", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_CONTAMINATED_SOILS_SW = 0) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        If Model.PRCR_CRE_CONDITION_ID = 1 Then
                                                            If result_LTV <= 50 Then
                                                                backgroundColor = "orange"
                                                                textColor = "black"
                                                            Else
                                                                backgroundColor = "red"
                                                                textColor = "white"
                                                            End If
                                                        Else
                                                            backgroundColor = "red"
                                                            textColor = "white"
                                                        End If
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtSoils", If(Model.CRGU_CONTAMINATED_SOILS_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtSoils_1", If(Model.CRGU_CONTAMINATED_SOILS_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTAMINATED_SOILS_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtSoils_2", If(Model.CRGU_CONTAMINATED_SOILS_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTAMINATED_SOILS_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtSoils_3", If(Model.CRGU_CONTAMINATED_SOILS_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_CONTAMINATED_SOILS_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblAligned", "Project aligned with sector plan", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PROJECT_ALIGNED_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else

                                                    backgroundColor = "black"
                                                    textColor = "white"
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtAligned", If(Model.CRGU_PROJECT_ALIGNED_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtAligned_1", If(Model.CRGU_PROJECT_ALIGNED_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PROJECT_ALIGNED_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtAligned_2", If(Model.CRGU_PROJECT_ALIGNED_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PROJECT_ALIGNED_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtAligned_3", If(Model.CRGU_PROJECT_ALIGNED_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PROJECT_ALIGNED_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                            <!-- Specificities - 'PROPERTY PROMOTION or DEVELOPMENT' - 'Retail' -->
                            @If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 2 Or Model.PRCR_COMMERCIAL_RE_PRJ_ID = 3) And (Model.PRCR_RE_TYPE_ID = 6) Then
                                @<table style="margin-left: 24px;">
                                    <tr>
                                        <td>
                                            @Html.TextBox("lblPrimeLoc", "Prime location", New With {.class = "form-control input-sm Style_6", .readonly = "readonly"})
                                        </td>
                                        <td>
                                            @Html.TextBox("lblYes", "Yes", New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = "background-color: lightgrey;"})
                                        </td>
                                        <td>
                                            @Code
                                                If (Model.CRGU_PRIME_LOCATION_SW = 1) Then
                                                    backgroundColor = "MediumSeaGreen"
                                                    textColor = "black"
                                                Else
                                                    If Model.MADB_CLIENT_SW = 0 Then
                                                        backgroundColor = "black"
                                                        textColor = "white"
                                                    Else
                                                        backgroundColor = "red"
                                                        textColor = "white"
                                                    End If
                                                End If

                                                strStyle = "background-color: " & backgroundColor & "; color: " & textColor & ";"
                                            End Code
                                            @Html.TextBox("txtPrimeLoc", If(Model.CRGU_PRIME_LOCATION_SW = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = strStyle, .tag2 = "deci"})
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_1 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_1", If(Model.CRGU_PRIME_LOCATION_SW_1 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_1)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_2 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_2", If(Model.CRGU_PRIME_LOCATION_SW_2 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_2)})
                                            End If
                                        </td>
                                        <td>
                                            @if (Model.PROJ_STATUS_FLOW_ID_3 > 0) Then
                                                @Html.TextBox("txtPrimeLoc_3", If(Model.CRGU_PRIME_LOCATION_SW_3 = 1, "Yes", "No"), New With {.class = "form-control input-sm Style_7", .readonly = "readonly", .style = GetStyleColor(Model.CRGU_CLR_PRIME_LOCATION_ID_3)})
                                            End If
                                        </td>
                                    </tr>
                                </table>
                            End if

                        </div>
                    </div>
                </div>

                @*Status 9 = 'Under review'*@
                @If (Model.PROJ_STATUS_ID <> 9) Then

                    '<!--COLUMN 3-->
                    @<div class="column">
                        <div Class="admin-card">
                            <div Class="admin-card-body">

                                <Table Class="form-group form-group-sm" style="margin-left: 10px; margin-right: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("MinDecLvl", "Min. Decision Level:", New With {.class = "control-label", .style = "font-weight: bold;"})
                                        </td>
                                        <td>
                                            @Html.TextBox("txtDeciLevel", "", New With {.class = "form-control input-sm", .readonly = "readonly", .disabled = "disabled", .style = "width: 440px;"})
                                        </td>
                                    </tr>
                                </Table>
                                <table id="deviationMotivTitle" class="form-group form-group-sm" style="margin-left: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("Deviation motivations (*)    (1 choice minimum):", New With {.class = "control-label", .style = "font-weight: bold;"})
                                        </td>
                                    </tr>
                                </table>
                                <table id="deviationMotivTable" class="form-group form-group-sm" style="margin-left: 40px;">
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("nbr1", "1. (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Html.DropDownList("DropDownDeviatMotiv_1", CType(ViewBag.SelectDeviatMotiv_1, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm", .style = "width: 250px;", .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("nbr2", "2.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Html.DropDownList("DropDownDeviatMotiv_2", CType(ViewBag.SelectDeviatMotiv_2, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm", .style = "width: 250px;", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Html.Label("nbr3", "3.", New With {.class = "control-label"})
                                        </td>
                                        <td>
                                            @Html.DropDownList("DropDownDeviatMotiv_3", CType(ViewBag.SelectDeviatMotiv_3, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm", .style = "width: 250px;", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                </table>
                                <table id="argumentsTable" class="form-group form-group-sm" style="margin-left: 10px; margin-right: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("Additional mitigation arguments:", New With {.class = "control-label", .style = "font-weight: bold;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>
                                            @Code
                                                If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                                    strStyle = "width: 560px;"
                                                Else
                                                    strStyle = "width: 640px;"
                                                End If
                                            End Code
                                            @Html.TextArea("txtArgument", Model.GUID_OTHER_COMMENT_NM, New With {.class = "form-control input-sm", .style = strStyle, .rows = 3, .maxlength = 2000, .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                </table>

                                <script>
                                    function DecisionByColor() {
                                        var inputs = document.querySelectorAll('input[tag2="deci"]');
                                        var intFinalDecision = -1;
                                        var intNewDecision = -1;
                                        var swGuidelinesNOK = document.getElementById("txtSwGuidelinesNOK").value;

                                        for (var i = 0; i < inputs.length; i++) {

                                            var textbox = inputs[i];
                                            var color = textbox.style.backgroundColor.toLowerCase();

                                            if (color === "mediumseagreen") {
                                                intNewDecision = 0;
                                            } else if (color === "orange") {
                                                intNewDecision = 2;
                                            } else if (color === "red") {
                                                intNewDecision = 3;
                                            } else if (color === "black") {
                                                intNewDecision = 4;
                                            } else {
                                                intNewDecision = -1;
                                            }

                                            if (intNewDecision > intFinalDecision) {
                                                intFinalDecision = intNewDecision;
                                            }
                                        }

                                        if (intFinalDecision === 0) {
                                            document.getElementById("txtDeciLevel").value = "Usual delegation";
                                            txtDeciLevel.style.backgroundColor = "mediumseagreen";
                                            txtDeciLevel.style.color = "black";
                                            if (swGuidelinesNOK == 0) {
                                                document.getElementById("deviationMotivTitle").style.display = "none";
                                                document.getElementById("deviationMotivTable").style.display = "none";
                                                document.getElementById("argumentsTable").style.display = "none";
                                            }
                                        } else if (intFinalDecision === 2) {
                                            document.getElementById("txtDeciLevel").value = "Decision in CDC Regional 100% with deviation motivations";
                                            txtDeciLevel.style.backgroundColor = "orange";
                                            txtDeciLevel.style.color = "black";
                                        } else if (intFinalDecision === 3) {
                                            document.getElementById("txtDeciLevel").value = "Decision in CDC Central with deviation motivations";
                                            txtDeciLevel.style.backgroundColor = "red";
                                            txtDeciLevel.style.color = "white";
                                        } else if (intFinalDecision === 4) {
                                            document.getElementById("txtDeciLevel").value = "Refusal: out of CRE guidelines";
                                            txtDeciLevel.style.backgroundColor = "black";
                                            txtDeciLevel.style.color = "white";
                                            if (swGuidelinesNOK == 0) {
                                                document.getElementById("deviationMotivTitle").style.display = "none";
                                                document.getElementById("deviationMotivTable").style.display = "none";
                                                document.getElementById("argumentsTable").style.display = "none";
                                            }
                                        } else {
                                            document.getElementById("txtDeciLevel").value = "Error in decision";
                                            txtDeciLevel.style.backgroundColor = "blue";
                                            txtDeciLevel.style.color = "white";
                                        }
                                    }
                                </script>
                            </div>
                        </div>

                        <!--Decision-->
                        <div class="admin-card">
                            <div class="admin-card-header">
                                <h4 class="admin-card-title">Decision</h4>
                            </div>
                            <div class="admin-card-body" id="blockDecision">

                                <table class="form-group form-group-sm" style="margin-left: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("Do the ImmoTool data match the committee's decision? (*)", New With {.class = "control-label"})
                                        </td>
                                        <td>
                                            <select id="DropDownMatchCommittee" style="width: 60px;" class="form-control input-sm" required onchange="swChange = true;">
                                                <option value="1" @(If(Model.DECI_IMMOTOOL_SW = 1, "selected", ""))>Yes</option>
                                                <option value="0" @(If(Model.DECI_IMMOTOOL_SW = 0, "selected", ""))>No</option>
                                            </select>
                                        </td>
                                    </tr>
                                </table>
                                <table class="form-group form-group-sm" style="margin-left: 10px;">
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Decision level (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Html.DropDownList("DropDownDeciLevel", CType(ViewBag.SelectDeciLevel, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm", .style = "width: 250px;", .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Decision (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Html.DropDownList("DropDownDecision", CType(ViewBag.SelectDecision, IEnumerable(Of SelectListItem)), Nothing, New With {.class = "form-control input-sm", .style = "width: 100px;", .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Decision date (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Html.TextBox("txtDeciDate", Model.DECI_DECISION_DATE_DT.ToString("dd-MM-yyyy"), New With {.class = "form-control input-sm", .style = "width: 80px;", .required = "required", .id = "txtDeciDate", .pattern = "\d{2}-\d{2}-\d{4}", .title = "Please enter a date in the format dd-mm-yyyy", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Rationale (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Code
                                                If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                                    strStyle = "width: 460px;"
                                                Else
                                                    strStyle = "width: 530px;"
                                                End If
                                            End Code
                                            @Html.TextArea("txtRationale", Model.DECI_RATIONALE_NM, New With {.class = "form-control input-sm", .style = strStyle, .rows = 2, .maxlength = 2000, .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Condition(s) (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Code
                                                If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                                    strStyle = "width: 460px;"
                                                Else
                                                    strStyle = "width: 530px;"
                                                End If
                                            End Code
                                            @Html.TextArea("txtDeciCondition", Model.DECI_CONDTIONS_NM, New With {.class = "form-control input-sm", .style = strStyle, .rows = 2, .maxlength = 2000, .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-bottom: 5px;">
                                            @Html.Label("Collateral(s) (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-bottom: 5px;">
                                            @Code
                                                If (Model.PRCR_COMMERCIAL_RE_PRJ_ID = 1) Then
                                                    strStyle = "width: 460px;"
                                                Else
                                                    strStyle = "width: 530px;"
                                                End If
                                            End Code
                                            @Html.TextArea("txtCollateral", Model.DECI_COLLATERALS_NM, New With {.class = "form-control input-sm", .style = strStyle, .rows = 2, .maxlength = 2000, .required = "required", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                </table>
                                <table class="form-group form-group-sm" style="margin-left: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("Committee members (*)    (1 choice minimum):", New With {.class = "control-label"})
                                        </td>
                                    </tr>
                                </table>
                                <table class="form-group form-group-sm" style="margin-left: 40px; border: 1px solid lightgrey;">
                                    <tr>
                                        <td style="padding-left: 5px;"></td>
                                        <td style="padding: 5px;">
                                            @Html.Label("User Id", New With {.class = "control-label"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td></td>
                                        <td style="padding: 5px;">
                                            @Html.Label("User Id", New With {.class = "control-label"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("nbr_1", "1. (*)", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser1", Model.DECM_USER_ID_1, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td>
                                            @Html.Label("nbr_6", "6.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser6", Model.DECM_USER_ID_6, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("nbr_2", "2.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser2", Model.DECM_USER_ID_2, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td>
                                            @Html.Label("nbr_7", "7.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser7", Model.DECM_USER_ID_7, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("nbr_3", "3.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser3", Model.DECM_USER_ID_3, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td>
                                            @Html.Label("nbr_8", "8.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser8", Model.DECM_USER_ID_8, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("nbr_4", "4.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser4", Model.DECM_USER_ID_4, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td>
                                            @Html.Label("nbr_9", "9.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser9", Model.DECM_USER_ID_9, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("nbr_5", "5.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser5", Model.DECM_USER_ID_5, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="width: 30px;"></td>
                                        <td>
                                            @Html.Label("nbr_10", "10.", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding: 5px;">
                                            @Html.TextBox("txtUser10", Model.DECM_USER_ID_10, New With {.class = "form-control input-sm", .style = "width: 70px;", .maxlength = "8", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                </table>
                                <table class="form-group form-group-sm" style="margin-left: 10px;">
                                    <tr>
                                        <td>
                                            @Html.Label("Contact person (*):", New With {.class = "control-label"})
                                        </td>
                                    </tr>
                                </table>
                                <table class="form-group form-group-sm" style="margin-left: 10px; margin-right: 5px; border: 1px solid lightgrey;">
                                    <tr>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("Name:", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-left: 1px;">
                                            @Html.TextBox("txtContactName", Model.DECI_CONTACT_NM, New With {.class = "form-control input-sm Style_1", .maxlength = "100", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("E-mail:", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-left: 1px;">
                                            @Html.TextBox("txtContactEmail", Model.DECI_CONTACT_EMAIL_NM, New With {.class = "form-control input-sm Style_1", .maxlength = "150", .onchange = "swChange = true;"})
                                        </td>
                                        <td style="padding-left: 5px;">
                                            @Html.Label("Phone:", New With {.class = "control-label"})
                                        </td>
                                        <td style="padding-left: 1px; padding-right: 2px;">
                                            @Html.TextBox("txtContactPhone", Model.DECI_CONTACT_PHONE_NR, New With {.class = "form-control input-sm Style_8", .maxlength = "20", .onchange = "swChange = true;"})
                                        </td>
                                    </tr>
                                </table>

                                <script>
                                    $(document).ready(function () {
                                        $("#txtDeciDate").datepicker({
                                            dateFormat: "dd-mm-yy",
                                            changeMonth: true,
                                            changeYear: true,
                                            showButtonPanel: true,
                                            firstDay: 1,            // Monday as the first day of the week
                                            yearRange: "2000:c",    // Shows years from 2000 to the current year
                                            maxDate: new Date()     // Prevents selecting future dates
                                        });
                                        applyGuidanceTabAccess();
                                    });
                                </script>

                            </div>
                        </div>
                    </div>
                End If

                @*Status 9 = 'Under review'*@
                @If (Model.PROJ_STATUS_ID = 9) Then
                    @<input type="hidden" id="DropDownDeviatMotiv_1" value="0" />
                    @<input type="hidden" id="DropDownDeviatMotiv_2" value="0" />
                    @<input type="hidden" id="DropDownDeviatMotiv_3" value="0" />
                    @<input type="hidden" id="txtArgument" value="" />
                End If
            </div>

            <script>
                $(document).ready(function () {

                    swChange = false;
                    currentTabId = getCurrentActiveTab();

                    formatAllTextboxes();
                    formatPercentage();

                    var projStatus = document.getElementById("txtProjStatusId").value;

                    // Status 9 = 'Under review'
                    if (projStatus != 9) {
                        DecisionByColor();
                    }

                    switch (projStatus) {
                        case "1":
                        case "2":
                            // Created, Initiated
                            document.getElementById('btnReadyDeci').style.display = 'inline-block';
                            document.getElementById('btnPDFsynth').style.display = 'inline-block';
                            document.getElementById('btnDeciTaken').style.display = 'none';
                            document.getElementById('btnPDFminut').style.display = 'none';
                            document.getElementById('btnReadyCS').style.display = 'none';
                            document.getElementById("blockDecision").style.display = 'none';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';
                            break;
                        case "3":
                            // Ready for decision
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'inline-block';
                            document.getElementById('btnDeciTaken').style.display = 'inline-block';
                            document.getElementById('btnPDFminut').style.display = 'none';
                            document.getElementById('btnReadyCS').style.display = 'none';
                            document.getElementById("blockDecision").style.display = 'inline-block';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';
                            break;
                        case "5":
                            // Decision taken
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'none';
                            document.getElementById('btnPDFminut').style.display = 'inline-block';
                            document.getElementById("blockDecision").style.display = 'inline-block';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';

                            var FVT_Validated = true; // to do
                            var expMethod = document.getElementById("txtExpMethod").value;

                            if (document.getElementById("DropDownMatchCommittee").value == "1" && (FVT_Validated || expMethod == 1)) {

                                document.getElementById('btnDeciTaken').style.display = 'none';
                                document.getElementById('btnReadyCS').style.display = 'inline-block';
                                $('#DropDownDeciLevel, #DropDownDecision, #txtDeciDate, #DropDownMatchCommittee').prop('disabled', true);
                                $('#txtRationale, #txtDeciCondition, #txtCollateral').prop('disabled', true);
                                $('#txtUser1, #txtUser2, #txtUser3, #txtUser4, #txtUser5').prop('disabled', true);
                                $('#txtUser6, #txtUser7, #txtUser8, #txtUser9, #txtUser10').prop('disabled', true);

                            }
                            else {
                                document.getElementById('btnDeciTaken').style.display = 'inline-block';
                                document.getElementById('btnReadyCS').style.display = 'none'
                            }
                            break;
                        case "7":
                            // Refused
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'none';
                            document.getElementById('btnDeciTaken').style.display = 'inline-block';
                            document.getElementById('btnPDFminut').style.display = 'inline-block';
                            document.getElementById('btnReadyCS').style.display = 'none'
                            document.getElementById("blockDecision").style.display = 'inline-block';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';
                            break;
                        case "6":
                            // Ready for C&S
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'none';
                            document.getElementById('btnDeciTaken').style.display = 'none';
                            document.getElementById('btnPDFminut').style.display = 'inline-block';
                            document.getElementById('btnReadyCS').style.display = 'none'
                            document.getElementById("blockDecision").style.display = 'inline-block';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';
                            $('#DropDownDeciLevel, #DropDownDecision, #txtDeciDate, #DropDownMatchCommittee').prop('disabled', true);
                            $('#txtRationale, #txtDeciCondition, #txtCollateral').prop('disabled', true);
                            $('#txtUser1, #txtUser2, #txtUser3, #txtUser4, #txtUser5').prop('disabled', true);
                            $('#txtUser6, #txtUser7, #txtUser8, #txtUser9, #txtUser10').prop('disabled', true);
                            $('#txtContactName, #txtContactEmail, #txtContactPhone').prop('disabled', true);
                            break;
                        case "9":
                            // Under review
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'none';
                            document.getElementById('btnDeciTaken').style.display = 'none';
                            document.getElementById('btnPDFminut').style.display = 'none';
                            document.getElementById('btnReadyCS').style.display = 'none';
                            document.getElementById('btnReviewed').style.display = 'inline-block';
                            document.getElementById('btnPDFreview').style.display = 'inline-block';
                            break;
                        default:
                            alert("Status: " + projStatus); // to do: wat met andere statussen?
                            document.getElementById('saveCloseBtnGuid').style.display = 'none';
                            document.getElementById('saveBtnGuid').style.display = 'none';
                            document.getElementById('btnReadyDeci').style.display = 'none';
                            document.getElementById('btnPDFsynth').style.display = 'none';
                            document.getElementById('btnDeciTaken').style.display = 'none';
                            document.getElementById('btnPDFminut').style.display = 'none';
                            document.getElementById('btnReadyCS').style.display = 'none';
                            document.getElementById("blockDecision").style.display = 'none';
                            document.getElementById('btnReviewed').style.display = 'none';
                            document.getElementById('btnPDFreview').style.display = 'none';
                    }
                });
            </script>

            @*<script>
                    $('.analyze-tab').on('click', function (e) {
                        if (currentTabId == 'guidance') {
                            var targetTabId = $(this).data('tab');
                            SwitchTabWithPopup(targetTabId, swChange);
                            currentTabId = targetTabId;
                        }
                    });
                </script>*@

            <script>
                function formatAllTextboxes() {

                    var inputs = document.getElementsByTagName('input');

                    for (var i = 0; i < inputs.length; i++) {
                        var input = inputs[i]

                        if (input.type === 'text' && input.getAttribute('tag') === 'MyNumber') {

                            let start = input.selectionStart;
                            let end = input.selectionEnd;
                            let value = parseFloat(input.value.replace(',', '.'));

                            let integerPart = Math.floor(value);
                            let decimalPart = value - integerPart;
                            let formattedIntegerPart = integerPart.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
                            let formattedNumber = formattedIntegerPart;

                            if (decimalPart > 0) {
                                let roundedDecimalPart = decimalPart.toFixed(2);
                                let decimalString = roundedDecimalPart.substring(2);
                                formattedNumber = formattedIntegerPart + "," + decimalString;
                            }

                            input.value = formattedNumber;

                            input.setSelectionRange(start, end);
                        }
                    }
                }

                function formatPercentage() {

                    var inputs = document.querySelectorAll('input[tag3="MyPct"]');

                    for (var i = 0; i < inputs.length; i++) {
                        var textbox = inputs[i];
                        textbox.value = textbox.value + " %";
                    }
                }

                function unformatAllTextboxes() {

                    var inputs = document.getElementsByTagName('input');

                    for (var i = 0; i < inputs.length; i++) {

                        var input = inputs[i];

                        if (input.type === 'text' && input.getAttribute('tag') === 'MyNumber') {

                            let start = input.selectionStart;
                            let end = input.selectionEnd;
                            let value = input.value;
                            let unformattedNumber = value.replace(/\./g, '').replace(/,/g, '.');
                            input.value = unformattedNumber;
                            input.setSelectionRange(start, end);

                        }
                    }
                }

                window.unFormatThisNumber = function (input) {
                    var value = input.value;
                    value = value.replace(/\./g, '');  // Replace all dots with nothing
                    value = value.replace(/\,/g, '.'); // Replace all commas with dots
                    input.value = value;
                };
            </script>

            <!-- Guidance tab action buttons -->
            <div Class="admin-action-buttons">
                <div Class="admin-action-left">
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save-close" id="saveCloseBtnGuid">
                        <Span Class="glyphicon glyphicon-floppy-saved"></Span>Save And Close file
                    </Button>
                    <Button type="button" Class="btn btn-success analyze-btn analyze-btn-save" id="saveBtnGuid">
                        <Span Class="glyphicon glyphicon-floppy-disk"></Span>Save
                    </Button>
                </div>
                <div Class="admin-action-right">
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save-close" id="btnReadyDeci">
                        <Span Class="glyphicon glyphicon-forward"></Span>Ready for decision
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save" id="btnPDFsynth">
                        <Span Class="glyphicon glyphicon-print"></Span>PDF - Synthesis
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save-close" id="btnDeciTaken">
                        <Span Class="glyphicon glyphicon-thumbs-up"></Span>Decision taken
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save" id="btnPDFminut">
                        <Span Class="glyphicon glyphicon-print"></Span>PDF - Decision minutes
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save-close" id="btnReadyCS">
                        <Span Class="glyphicon glyphicon-fast-forward"></Span>Ready for C&S
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save-close" id="btnReviewed">
                        <Span Class="glyphicon glyphicon-thumbs-up"></Span>Reviewed
                    </Button>
                    <Button type="button" Class="btn btn-primary analyze-btn analyze-btn-save" id="btnPDFreview">
                        <Span Class="glyphicon glyphicon-print"></Span>PDF - Review
                    </Button>
                    <Button type="button" Class="btn btn-default analyze-btn analyze-btn-cancel" id="cancelBtnGuid">
                        <Span Class="glyphicon glyphicon-remove"></Span>Cancel
                    </Button>
                </div>
            </div>

            <script>
                document.getElementById('saveCloseBtnGuid').addEventListener('click', function () {
                    saveGuidanceTab(true);
                });
            </script>

            <script>
                document.getElementById('saveBtnGuid').addEventListener('click', function () {
                    saveGuidanceTab(false);
                });
            </script>

            <script>
                document.getElementById('btnReadyDeci').addEventListener('click', function () {

                    // status change to "Ready for decision"
                    StatusChange(3);

                    document.getElementById('btnReadyDeci').style.display = 'none';

                    document.getElementById("blockDecision").style.display = 'inline-block';
                    document.getElementById('btnDeciTaken').style.display = 'inline-block';

                });
            </script>

            <script>
                document.getElementById('btnPDFsynth').addEventListener('click', function () {
                    alert("PDF - Synthesis: to do");
                });
            </script>

            <script>
                document.getElementById('btnDeciTaken').addEventListener('click', function () {
                    saveDecision();
                });
            </script>

            <script>
                document.getElementById('btnPDFminut').addEventListener('click', function () {
                    alert("PDF - Decision minutes: to do");
                });
            </script>

            <script>
                document.getElementById('btnReadyCS').addEventListener('click', function () {

                    var messages = [];
                    var focusField;
                    var contactName = document.getElementById("txtContactName");
                    var contactEmail = document.getElementById("txtContactEmail");
                    var contactPhone = document.getElementById("txtContactPhone");

                    removeAlert();

                    if (!contactName.value) {
                        messages.push("Name of contact person is required.");
                        if (focusField == null) {
                            focusField = contactName;
                        }
                    }
                    if (!contactEmail.value) {
                        messages.push("E-mail of contact person is required.");
                        if (focusField == null) {
                            focusField = contactEmail;
                        }
                    }
                    if (!contactPhone.value) {
                        messages.push("Phone of contact person is required.");
                        if (focusField == null) {
                            focusField = contactPhone;
                        }
                    }

                    if (messages.length === 0) {

                        // status change to "Ready for C&S"
                        StatusChange(6).then(() => {

                            saveIndicatorsAndColors();

                        });

                    } else {

                        // Validation failed
                        showErrorMessage('Validation failed', messages.join('<br>'));
                        if (focusField != null) {
                            focusField.focus();
                        }
                        event.preventDefault(); // Prevent form submission
                    }
                });
            </script>

            <script>
                document.getElementById('btnReviewed').addEventListener('click', function () {

                    // status change to "Reviewed"
                    StatusChange(10).then(() => {

                        saveIndicatorsAndColors();

                    });

                });
            </script>

            <script>
                document.getElementById('btnPDFreview').addEventListener('click', function () {
                    alert("PDF - Review: to do");
                });
            </script>

            <script>
                document.getElementById('cancelBtnGuid').addEventListener('click', function () {
                    if (swChange == true) {
                        $('#cancelConfirmModal').modal('show');
                    } else {
                        returnToTaskList();
                    }
                });
            </script>

            <script>
                function saveGuidanceTab(saveAndClose, callback, isTabSwitch) {

                    isTabSwitch = isTabSwitch || false;

                    var messages = [];
                    var focusField;
                    var projStatus = document.getElementById("txtProjStatusId").value;

                    removeAlert();
                    unformatAllTextboxes();

                    // Status 9 = 'Under review'
                    if (projStatus != 9) {

                        // check 'deviation motivations'
                        if (document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() == "orange" || document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() == "red" || document.getElementById("txtSwGuidelinesNOK").value == 1) {
                            if (saveAndClose == false && !isTabSwitch && document.getElementById("DropDownDeviatMotiv_1").value == "0" && document.getElementById("DropDownDeviatMotiv_2").value == "0" && document.getElementById("DropDownDeviatMotiv_3").value == "0") {
                                messages.push("At least 1 deviation motivation is required.");
                                if (focusField == null) {
                                    focusField = document.getElementById("DropDownDeviatMotiv_1");
                                }
                            }
                            else {
                                if (
                                    (document.getElementById("DropDownDeviatMotiv_1").value == document.getElementById("DropDownDeviatMotiv_2").value && document.getElementById("DropDownDeviatMotiv_1").value != "0") ||
                                    (document.getElementById("DropDownDeviatMotiv_1").value == document.getElementById("DropDownDeviatMotiv_3").value && document.getElementById("DropDownDeviatMotiv_1").value != "0") ||
                                    (document.getElementById("DropDownDeviatMotiv_2").value == document.getElementById("DropDownDeviatMotiv_3").value && document.getElementById("DropDownDeviatMotiv_2").value != "0")
                                ) {
                                    messages.push("You can't choose the same deviation motivation twice.");
                                    if (focusField == null) {
                                        focusField = document.getElementById("DropDownDeviatMotiv_1");
                                    }
                                }
                            }
                        }
                        else {
                            document.getElementById("DropDownDeviatMotiv_1").value = 0;
                            document.getElementById("DropDownDeviatMotiv_2").value = 0;
                            document.getElementById("DropDownDeviatMotiv_3").value = 0;
                        }
                    }

                    if (messages.length === 0) {

                        // Proceed with saving the form "Guidance"
                        var intDecision

                        // Status 9 = 'Under review'
                        if (projStatus != 9) {

                            if (document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() === "mediumseagreen") {
                                intDecision = 0;
                            } else if (document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() === "orange") {
                                intDecision = 2;
                            } else if (document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() === "red") {
                                intDecision = 3;
                            } else if (document.getElementById("txtDeciLevel").style.backgroundColor.toLowerCase() === "black") {
                                intDecision = 4;
                            } else {
                                intDecision = -1;
                            }

                        } else {
                            intDecision = -1;
                        }

                        var guidanceData = {
                            PROJ_ID: document.getElementById("txtProjId").value || 0,
                            PROJ_STATUS_ID: document.getElementById("txtProjStatusId").value || 0,
                            PROJ_STATUS_FLOW_ID: document.getElementById("txtProjStatusFlowId").value || 0,
                            GUID_OTHER_REAL_ESTATE_AM: parseFloat(parseFloat(document.getElementById("txtRealEstVal").value).toFixed(2)) || 0,
                            GUID_OTHER_REAL_ESTATE_OUTSTANDING_AM: parseFloat(parseFloat(document.getElementById("txtRealEstOut").value).toFixed(2)) || 0,
                            GUID_RENTAL_INCOMES_EXISTING_AM: parseFloat(parseFloat(document.getElementById("txtExRental").value).toFixed(2)) || 0,
                            GUID_CREDIT_CHARGES_EXISTING_AM: parseFloat(parseFloat(document.getElementById("txtExCredit").value).toFixed(2)) || 0,
                            GUID_EBIDTA_AM: parseFloat(parseFloat(document.getElementById("txtEBITDA").value).toFixed(2)) || 0,
                            GUID_MAX_PRJ_RISK_AM: parseFloat(parseFloat(document.getElementById("txtProjRisk").value).toFixed(2)) || 0,
                            SPNS_NET_ASSETS_AM: parseFloat(parseFloat(document.getElementById("txtNetAssets").value).toFixed(2)) || 0,
                            SPNS_SECURED_INCOME_AM: parseFloat(parseFloat(document.getElementById("txtIncome").value).toFixed(2)) || 0,
                            GUID_CLIENT_PRJ_EXPRNCE_ID: document.getElementById("DropDownProjExperience").value || 0,
                            GUID_DECISION_LEVEL_ID: intDecision || 0,
                            MOTI_ID_1: document.getElementById("DropDownDeviatMotiv_1").value || 0,
                            MOTI_ID_2: document.getElementById("DropDownDeviatMotiv_2").value || 0,
                            MOTI_ID_3: document.getElementById("DropDownDeviatMotiv_3").value || 0,
                            GUID_OTHER_COMMENT_NM: document.getElementById("txtArgument").value || ''
                        };

                        fetch('/Analysis/Save_RE_GUID', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json', },
                            body: JSON.stringify(guidanceData),
                        })
                            .then(response => {
                                if (!response.ok) {
                                    throw new Error('Network response was not ok');
                                }
                                return response.json();
                            })
                            .then(data => {
                                if (data.success) {

                                    formatAllTextboxes();
                                    formatPercentage();
                                    showSuccessMessage('Guidance data saved successfully');
                                    markDataAsClean();
                                    swChange = false;

                                    if (isTabSwitch) {
                                        if (typeof callback === 'function') {
                                            callback();
                                        }
                                    } else if (saveAndClose) {
                                        markTabAsSaved('guidance', saveAndClose);
                                        // Return to tasklist after short delay
                                        setTimeout(function () {
                                            returnToTaskList();
                                        }, 1000);
                                    } else {
                                        markTabAsSaved('guidance', saveAndClose);
                                        // Remove alert after short delay
                                        setTimeout(function () {
                                            removeAlert();
                                        }, 2000);
                                    }
                                } else {

                                    console.error('Error saving guidance data: ', response.message);
                                    showErrorMessage('Save failed', response.message || 'Failed to save guidance data');
                                    markDataAsDirty()

                                }
                            })
                            .catch(error => {
                                console.error('Error saving guidance data: ', error);
                                showErrorMessage('Save error', 'Failed to save guidance data', +error);
                            });

                    } else {

                        // Validation failed
                        showErrorMessage('Validation failed', messages.join('<br>'));
                        if (focusField != null) {
                            focusField.focus();
                        }
                        event.preventDefault(); // Prevent form submission
                    }
                }
            </script>

            <script>
                function saveDecision() {

                    var messages = [];
                    var focusField;

                    removeAlert();
                    unformatAllTextboxes();

                    // check 'decision date'
                    var decisionDate = document.getElementById("txtDeciDate");
                    var dateParts = decisionDate.value.split('-');
                    var currentDate = new Date();

                    if (dateParts.length !== 3 || dateParts[0].length !== 2 || dateParts[1].length !== 2 || dateParts[2].length !== 4) {
                        messages.push("Please enter a valid decision date in the format dd-mm-yyyy.");
                        if (focusField == null) {
                            focusField = decisionDate;
                        }
                    } else {
                        // Additional validation to check if the date is valid
                        var day = parseInt(dateParts[0], 10);
                        var month = parseInt(dateParts[1], 10) - 1; // Months are 0-based in JavaScript
                        var year = parseInt(dateParts[2], 10);
                        var date = new Date(year, month, day);

                        if (date.getFullYear() !== year || date.getMonth() !== month || date.getDate() !== day) {
                            messages.push("Please enter a valid decision date in the format dd-mm-yyyy.");
                            if (focusField == null) {
                                focusField = decisionDate;
                            }
                        } else {
                            if (year < 2000) {
                                messages.push("Please enter a decision date from the year 2000 or later.");
                                if (focusField == null) {
                                    focusField = decisionDate;
                                }
                            } else if (date > currentDate) {
                                messages.push("Please enter a decision date that is not in the future.");
                                if (focusField == null) {
                                    focusField = decisionDate;
                                }
                            }
                        }
                    }

                    // check 'rationale'
                    var rationale = document.getElementById("txtRationale");
                    if (!rationale.value) {
                        messages.push("Rationale is required.");
                        if (focusField == null) {
                            focusField = rationale;
                        }
                    }

                    // check 'conditions'
                    var conditions = document.getElementById("txtDeciCondition");
                    if (!conditions.value) {
                        messages.push("Condition is required.");
                        if (focusField == null) {
                            focusField = conditions;
                        }
                    }

                    // check 'collaterals'
                    var collaterals = document.getElementById("txtCollateral");
                    if (!collaterals.value) {
                        messages.push("Collateral is required.");
                        if (focusField == null) {
                            focusField = collaterals;
                        }
                    }

                    // check on combination of 'committee members'
                    if (!document.getElementById("txtUser1").value && !document.getElementById("txtUser2").value && !document.getElementById("txtUser3").value && !document.getElementById("txtUser4").value && !document.getElementById("txtUser5").value && !document.getElementById("txtUser6").value && !document.getElementById("txtUser7").value && !document.getElementById("txtUser8").value && !document.getElementById("txtUser9").value && !document.getElementById("txtUser10").value) {
                        messages.push("At least 1 committee member is required.");
                        if (focusField == null) {
                            focusField = document.getElementById("txtUser1");
                        }
                    }
                    else {
                        if (
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser2").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser3").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser4").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser5").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser6").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser7").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser8").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser9").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser1").value == document.getElementById("txtUser10").value && document.getElementById("txtUser1").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser3").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser4").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser5").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser6").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser7").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser8").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser9").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser2").value == document.getElementById("txtUser10").value && document.getElementById("txtUser2").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser4").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser5").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser6").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser7").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser8").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser9").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser3").value == document.getElementById("txtUser10").value && document.getElementById("txtUser3").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser5").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser6").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser7").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser8").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser9").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser4").value == document.getElementById("txtUser10").value && document.getElementById("txtUser4").value != "") ||
                            (document.getElementById("txtUser5").value == document.getElementById("txtUser6").value && document.getElementById("txtUser5").value != "") ||
                            (document.getElementById("txtUser5").value == document.getElementById("txtUser7").value && document.getElementById("txtUser5").value != "") ||
                            (document.getElementById("txtUser5").value == document.getElementById("txtUser8").value && document.getElementById("txtUser5").value != "") ||
                            (document.getElementById("txtUser5").value == document.getElementById("txtUser9").value && document.getElementById("txtUser5").value != "") ||
                            (document.getElementById("txtUser5").value == document.getElementById("txtUser10").value && document.getElementById("txtUser5").value != "") ||
                            (document.getElementById("txtUser6").value == document.getElementById("txtUser7").value && document.getElementById("txtUser6").value != "") ||
                            (document.getElementById("txtUser6").value == document.getElementById("txtUser8").value && document.getElementById("txtUser6").value != "") ||
                            (document.getElementById("txtUser6").value == document.getElementById("txtUser9").value && document.getElementById("txtUser6").value != "") ||
                            (document.getElementById("txtUser6").value == document.getElementById("txtUser10").value && document.getElementById("txtUser6").value != "") ||
                            (document.getElementById("txtUser7").value == document.getElementById("txtUser8").value && document.getElementById("txtUser7").value != "") ||
                            (document.getElementById("txtUser7").value == document.getElementById("txtUser9").value && document.getElementById("txtUser7").value != "") ||
                            (document.getElementById("txtUser7").value == document.getElementById("txtUser10").value && document.getElementById("txtUser7").value != "") ||
                            (document.getElementById("txtUser8").value == document.getElementById("txtUser9").value && document.getElementById("txtUser8").value != "") ||
                            (document.getElementById("txtUser8").value == document.getElementById("txtUser10").value && document.getElementById("txtUser8").value != "") ||
                            (document.getElementById("txtUser9").value == document.getElementById("txtUser10").value && document.getElementById("txtUser9").value != "")
                        ) {
                            messages.push("You can't enter the same committee member twice.");
                            if (focusField == null) {
                                focusField = document.getElementById("txtUser1");
                            }
                        }
                    }

                    if (messages.length === 0) {

                        // Saving the part "Decision"

                        var decisionData = {
                            PROJ_ID: document.getElementById("txtProjId").value || 0,
                            PROJ_STATUS_ID: document.getElementById("txtProjStatusId").value || 0,
                            PROJ_STATUS_FLOW_ID: document.getElementById("txtProjStatusFlowId").value || 0,
                            DECI_IMMOTOOL_SW: document.getElementById("DropDownMatchCommittee").value || 0,
                            DECI_DECISION_LEVEL_ID: document.getElementById("DropDownDeciLevel").value || '',
                            DECI_DECISION_ID: document.getElementById("DropDownDecision").value || 0,
                            DECI_DECISION_DATE_DT: document.getElementById("txtDeciDate").value || '',
                            DECI_RATIONALE_NM: document.getElementById("txtRationale").value || '',
                            DECI_CONDTIONS_NM: document.getElementById("txtDeciCondition").value || '',
                            DECI_COLLATERALS_NM: document.getElementById("txtCollateral").value || '',
                            DECM_USER_ID_1: document.getElementById("txtUser1").value || '',
                            DECM_USER_ID_2: document.getElementById("txtUser2").value || '',
                            DECM_USER_ID_3: document.getElementById("txtUser3").value || '',
                            DECM_USER_ID_4: document.getElementById("txtUser4").value || '',
                            DECM_USER_ID_5: document.getElementById("txtUser5").value || '',
                            DECM_USER_ID_6: document.getElementById("txtUser6").value || '',
                            DECM_USER_ID_7: document.getElementById("txtUser7").value || '',
                            DECM_USER_ID_8: document.getElementById("txtUser8").value || '',
                            DECM_USER_ID_9: document.getElementById("txtUser9").value || '',
                            DECM_USER_ID_10: document.getElementById("txtUser10").value || '',
                            DECI_CONTACT_NM: document.getElementById("txtContactName").value || '',
                            DECI_CONTACT_EMAIL_NM: document.getElementById("txtContactEmail").value || '',
                            DECI_CONTACT_PHONE_NR: document.getElementById("txtContactPhone").value || ''
                        };

                        fetch('/Analysis/Save_RE_DECI', {
                            method: 'POST',
                            headers: { 'Content-Type': 'application/json', },
                            body: JSON.stringify(decisionData),
                        })
                            .then(response => {
                                if (!response.ok) {
                                    throw new Error('Network response was not ok');
                                }
                                return response.json();
                            })
                            .then(data => {
                                if (data.success) {

                                    formatAllTextboxes();
                                    formatPercentage();

                                    showSuccessMessage('Decision data saved successfully');
                                    markDataAsClean();
                                    swChange = false;

                                    // Approved
                                    if (document.getElementById("DropDownDecision").value == "1") {

                                        // status change to "Decision taken"
                                        StatusChange(5);

                                        document.getElementById('btnPDFsynth').style.display = 'none';
                                        document.getElementById('btnPDFminut').style.display = 'inline-block';

                                        var FVT_Validated = true; // to do
                                        var expMethod = document.getElementById("txtExpMethod").value;

                                        if (document.getElementById("DropDownMatchCommittee").value == "1" && (FVT_Validated || expMethod == 1)) {

                                            document.getElementById('btnDeciTaken').style.display = 'none';
                                            document.getElementById('btnReadyCS').style.display = 'inline-block';
                                            $('#DropDownDeciLevel, #DropDownDecision, #txtDeciDate, #DropDownMatchCommittee').prop('disabled', true);
                                            $('#txtRationale, #txtDeciCondition, #txtCollateral').prop('disabled', true);
                                            $('#txtUser1, #txtUser2, #txtUser3, #txtUser4, #txtUser5').prop('disabled', true);
                                            $('#txtUser6, #txtUser7, #txtUser8, #txtUser9, #txtUser10').prop('disabled', true);

                                            setTimeout(function () { removeAlert(); }, 2000);
                                        }
                                        else {

                                            if (document.getElementById("DropDownMatchCommittee").value != "1") {
                                                messages.push("If this file needs to move to the next status, you must answer 'Yes' to the question.");
                                                if (focusField == null) {
                                                    focusField = document.getElementById("DropDownMatchCommittee");
                                                }
                                            }
                                            if (!FVT_Validated && expMethod != 1) {
                                                messages.push("If this file needs to move to the next status, FVT should be validated or the expertise methodology should be 'Immotool'.");
                                            }
                                            showErrorMessage('Warning', messages.join('<br>'));
                                            if (focusField != null) {
                                                focusField.focus();
                                            }
                                        }
                                    }
                                    // Refused
                                    else {

                                        // status change to "Decision taken"
                                        StatusChange(5).then(() => {

                                            // status change to "Refused"
                                            return StatusChange(7);

                                        });

                                        // Return to tasklist after short delay
                                        setTimeout(function () { returnToTaskList(); }, 1000);
                                    }

                                } else {
                                    console.error('Error saving decision data: ', response.message);
                                    showErrorMessage('Save failed', response.message || 'Failed to save decision data');
                                    markDataAsDirty()
                                }
                            })
                            .catch(error => {
                                console.error('Error saving decision data: ', error);
                                showErrorMessage('Save error', 'Failed to save decision data', +error);
                            });
                    } else {

                        // Validation failed
                        showErrorMessage('Validation failed', messages.join('<br>'));
                        if (focusField != null) {
                            focusField.focus();
                        }
                        event.preventDefault(); // Prevent form submission
                    }
                }
            </script>

            <script>
                function getColorValue(textBoxId) {

                    var element = document.getElementById(textBoxId);
                    if (!element) return "-1"; // Return -1 if element not found

                    var bgColor = element.style.backgroundColor.toLowerCase();

                    if (bgColor === "mediumseagreen") {
                        return "00";
                    } else if (bgColor === "lightgrey" || bgColor === "lightgray") {
                        return "01";
                    } else if (bgColor === "orange") {
                        return "02";
                    } else if (bgColor === "red") {
                        return "03";
                    } else if (bgColor === "black") {
                        return "04";
                    } else {
                        return "-1";
                    }
                }
            </script>

            <script>
                function getTextValue(textBoxId, typeId) {

                    var element = document.getElementById(textBoxId);
                    if (!element) return null; // Return null if element not found

                    if (typeId == 1) {
                        return parseFloat(parseFloat(element.value).toFixed(2));
                    } else {
                        return element.value;
                    }
                }
            </script>

            <script>
                function getSwitchValue(textBoxId) {

                    var element = document.getElementById(textBoxId);
                    if (!element) return -1; // Return -1 if element not found

                    if (element.value == "Yes") {
                        return 1;
                    } else if (element.value == "No") {
                        return 0;
                    } else {
                        return -1;
                    }
                }
            </script>

            <script>
                function saveIndicatorsAndColors() {

                    unformatAllTextboxes();

                    var creProject = document.getElementById("txtCreProject").value;
                    var colorOwnFunds;
                    var amountOwnFunds;

                    if (creProject == 1) {
                        colorOwnFunds = getColorValue("txtOwnFunds");
                        amountOwnFunds = getTextValue("txtOwnFunds", 1) || 0;
                    } else {
                        colorOwnFunds = getColorValue("txtOwnFund");
                        amountOwnFunds = getTextValue("txtOwnFund", 1) || 0;
                    }

                    var indicatorsData = {
                        PROJ_ID: document.getElementById("txtProjId").value || 0,
                        PROJ_STATUS_ID: document.getElementById("txtProjStatusId").value || 0,
                        PROJ_STATUS_FLOW_ID: document.getElementById("txtProjStatusFlowId").value || 0,
                        CRGU_CLR_LICENSE_ISSUED_ID: getColorValue("txtLicense"),
                        CRGU_CLR_LTV_PROJECT_ID: getColorValue("txtLTV"),
                        CRGU_CLR_LOCATION_ID: getColorValue("txtLocation"),
                        CRGU_CLR_OWN_FUNDS_PRESALES_ID: getColorValue("txtOwnPre"),
                        CRGU_CLR_OWN_FUNDS_ID: colorOwnFunds,
                        CRGU_CLR_PRESALES_ID: getColorValue("txtPresales"),
                        CRGU_CLR_DURATION_ID: getColorValue("txtDuration"),
                        CRGU_CLR_LTR_ID: getColorValue("txtLTR"),
                        CRGU_CLR_BULLET_ID: getColorValue("txtBullet"),
                        CRGU_CLR_COMM_CONT_PROJECT_ID: getColorValue("txtCommerc"),
                        CRGU_CLR_CONTAMINATED_SOILS_ID: getColorValue("txtSoils"),
                        CRGU_CLR_PROJECT_ALIGNED_ID: getColorValue("txtAligned"),
                        CRGU_CLR_COMPLIANT_BUILDING_ID: getColorValue("txtCompliant"),
                        CRGU_CLR_REBUILDING_YEAR_ID: getColorValue("txtReBuildingYear"),
                        CRGU_CLR_PRIME_LOCATION_ID: getColorValue("txtPrimeLoc"),
                        CRGU_CLR_COWORKING_ID: getColorValue("txtCoWork"),
                        CRGU_CLR_SALES_STRATEGY_ID: getColorValue("txtStrategy"),
                        CRGU_CLR_FIXED_EXIT_ID: getColorValue("txtFixedExit"),
                        CRGU_CLR_DURATION_SPECIFIC_ID: getColorValue("txtDurationSpec"),
                        CRGU_CLR_COMPLIANT_AFTER_TRANSF_ID: getColorValue("txtCondition"),
                        CRGU_CLR_RENTING_PROSPECTS_ID: getColorValue("txtProspect"),
                        CRGU_CLR_CONTINU_BUSS_MODEL_ID: getColorValue("txtContinuity"),
                        CRGU_CLR_LT_TENANCY_AGREEMENT_ID: getColorValue("txtTenancy"),
                        CRGU_CLR_QUALITY_OPERATOR_ID: getColorValue("txtQuality"),
                        CRGU_CLR_SPONSOR_CONTRIB_ID: getColorValue("txtSponsor"),
                        CRGU_LICENSE_ISSUED_SW: getSwitchValue("txtLicense"),
                        CRGU_LTV_PROJECT_AM: getTextValue("txtLTV", 1) || 0,
                        CRGU_LOCATION_NM: getTextValue("txtLocation", 2) || '',
                        CRGU_OWN_FUNDS_PRESALES_AM: getTextValue("txtOwnPre", 1) || 0,
                        CRGU_OWN_FUNDS_AM: amountOwnFunds,
                        CRGU_PRESALES_AM: getTextValue("txtPresales", 1) || 0,
                        CRGU_DURATION_AM: getTextValue("txtDuration", 2) || 0,
                        CRGU_LTR_AM: getTextValue("txtLTR", 1) || 0,
                        CRGU_BULLET_SW: getSwitchValue("txtBullet"),
                        CRGU_COMM_CONT_PROJECT_SW: getSwitchValue("txtCommerc"),
                        CRGU_CONTAMINATED_SOILS_SW: getSwitchValue("txtSoils"),
                        CRGU_PROJECT_ALIGNED_SW: getSwitchValue("txtAligned"),
                        CRGU_COMPLIANT_BUILDING_SW: getSwitchValue("txtCompliant"),
                        CRGU_REBUILDING_YEAR_AM: getTextValue("txtReBuildingYear", 2) || 0,
                        CRGU_PRIME_LOCATION_SW: getSwitchValue("txtPrimeLoc"),
                        CRGU_COWORKING_SW: getSwitchValue("txtCoWork"),
                        CRGU_SALES_STRATEGY_NM: getTextValue("txtStrategy", 2) || '',
                        CRGU_FIXED_EXIT_SW: getSwitchValue("txtFixedExit"),
                        CRGU_DURATION_SPECIFIC_AM: getTextValue("txtDurationSpec", 2) || 0,
                        CRGU_COMPLIANT_AFTER_TRANSF_SW: getSwitchValue("txtCondition"),
                        CRGU_RENTING_PROSPECTS_SW: getSwitchValue("txtProspect"),
                        CRGU_CONTINU_BUSS_MODEL_SW: getSwitchValue("txtContinuity"),
                        CRGU_LT_TENANCY_AGREEMENT_SW: getSwitchValue("txtTenancy"),
                        CRGU_QUALITY_OPERATOR_NM: getTextValue("txtQuality", 2) || '',
                        CRGU_SPONSOR_CONTRIB_AM: getTextValue("txtSponsor", 1) || 0,
                        CRGU_DSCR_CT: getTextValue("txtTotalDSCR", 1) || 0,
                        CRGU_OCCUPANCY_PERC_AM: getTextValue("txtOccupancyRate", 1) || 0,
                        DECI_CONTACT_NM: document.getElementById("txtContactName").value || '',
                        DECI_CONTACT_EMAIL_NM: document.getElementById("txtContactEmail").value || '',
                        DECI_CONTACT_PHONE_NR: document.getElementById("txtContactPhone").value || ''
                    };

                    fetch('/Analysis/Save_RE_CRGU', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json', },
                        body: JSON.stringify(indicatorsData),
                    })
                        .then(response => {
                            if (!response.ok) {
                                throw new Error('Network response was not ok');
                            }
                            return response.json();
                        })
                        .then(data => {
                            if (data.success) {

                                formatAllTextboxes();
                                formatPercentage();
                                showSuccessMessage('Indicators data saved successfully');
                                markDataAsClean();

                                // Go to next tab after short delay
                                setTimeout(function () {
                                    navigateToNextTab(document.getElementById("txtProjStatusId").value || 0, document.getElementById("txtCreProject").value || 0, document.getElementById("txtGoalId").value || 0, document.getElementById("txtBreyneLaw").value || 0);
                                }, 2000);

                            } else {

                                console.error('Error saving indicators data: ', response.message);
                                showErrorMessage('Save failed', response.message || 'Failed to save indicators data');
                                markDataAsDirty()

                            }
                        })
                        .catch(error => {
                            console.error('Error saving indicators data: ', error);
                            showErrorMessage('Save error', 'Failed to save indicators data', +error);
                        });

                }

                function applyGuidanceTabAccess() {
                    if (!window.guidanceTabAccess) return;

                    const isView = window.guidanceTabAccess === "VIEW";
                    console.log("Guidance Tab Access:", window.guidanceTabAccess);

                    $('#guidanceForm input, #guidanceForm select, #guidanceForm textarea').each(function () {
                        if ($(this).is('button')) return;
                        if (isView) {
                            $(this).prop('disabled', true);
                        }
                    });

                    $('#saveBtnGuid, #saveCloseBtnGuid, #cancelBtnGuid,' +
                        '#btnReadyDeci, #btnPDFsynth,' +
                        '#btnPDFminut, #btnReadyCS, #btnReviewed, #btnPDFreview')
                        .prop('disabled', false);

                    if (isView) {
                        $('#btnDeciTaken').prop('disabled', true);
                    } else {
                        $('#btnDeciTaken').prop('disabled', false);
                    }
                }

            </script>

            <script>
                function StatusChange(newStatusId) {

                    var statusData = {
                        projectId: document.getElementById("txtProjId").value || 0,
                        oldStatusId: document.getElementById("txtProjStatusId").value || 0,
                        oldStatusFlowid: document.getElementById("txtProjStatusFlowId").value || 0,
                        newStatusId: newStatusId
                    };

                    return fetch('/TaskList/ChangeProjectStatus', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json', },
                        body: JSON.stringify(statusData),
                    })
                        .then(response => {
                            if (!response.ok) {
                                throw new Error('Network response was not ok');
                            }
                            return response.json();
                        })
                        .then(data => {
                            if (data.success) {

                                var element = document.getElementById("txtProjStatusId");
                                if (element) {
                                    element.value = newStatusId;
                                    window.projectStatusId = newStatusId;
                                }

                                var element = document.getElementById("txtProjStatusFlowId");
                                if (element) {
                                    element.value = data.newStatusFlowid;
                                    window.projectFlowId = data.newStatusFlowid;
                                }

                            } else {
                                alert(response.message ? response.message : 'Failed to change status.');
                            }
                        })
                        .catch(error => {
                            alert('Status change failed.');
                        });
                }
            </script>

        </form>
    </div>
</div>

<!-- Modal for cancel confirmation -->
@Html.Partial("_CancelConfirmModal")
<!-- Modal for leave confirmation -->
@Html.Partial("_LeaveConfirmModal")

<script>
    window.guidanceTabAccess = '@ViewBag.Access';
</script>
