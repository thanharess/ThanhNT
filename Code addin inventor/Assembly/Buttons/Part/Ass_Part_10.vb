Imports System.Collections.Generic
Imports System.Runtime.InteropServices
Imports System.Windows.Forms
Imports System.Drawing
Imports System.Globalization
Imports Inventor

Namespace ToolInventor2020.Assembly.Buttons.Part
    Public Module Ass_Part_10

        Private isUpdatingGrid As Boolean = False

        Public Sub OnExecute(ByVal Context As NameValueMap)
            Try
                EditPartParametersFromAssembly()
            Catch ex As Exception
                MessageBox.Show("Lỗi: " & ex.Message, "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub EditPartParametersFromAssembly()
            Dim oApp As Inventor.Application = g_inventorApplication
            If oApp Is Nothing Then Return

            Dim oDoc As Document = oApp.ActiveDocument

            If Not TypeOf oDoc Is AssemblyDocument Then
                MessageBox.Show("Vui lòng mở một tài liệu Assembly trước.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
                Return
            End If

            Dim oOcc As ComponentOccurrence = Nothing
            Try
                oOcc = oApp.CommandManager.Pick(SelectionFilterEnum.kAssemblyLeafOccurrenceFilter, "Chọn một Part để chỉnh sửa tham số FX")
            Catch
                Return
            End Try

            If oOcc Is Nothing Then Return

            If oOcc.DefinitionDocumentType <> DocumentTypeEnum.kPartDocumentObject Then
                MessageBox.Show("Đối tượng được chọn không phải là Part.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim oPartDef As PartComponentDefinition = DirectCast(oOcc.Definition, PartComponentDefinition)
            Dim oPartDoc As PartDocument = DirectCast(oPartDef.Document, PartDocument)

            If Not oPartDoc.IsModifiable Then
                MessageBox.Show("Part này không thể chỉnh sửa (có thể là thư viện hoặc Content Center).", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim oParams As Parameters = oPartDef.Parameters
            Dim oModelParams As ModelParameters = oParams.ModelParameters

            If oModelParams.Count = 0 Then
                MessageBox.Show("Part này không có Model Parameter nào.", "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim result As Boolean = ShowParameterEditForm(oModelParams, oPartDoc)

            If result Then
                oPartDoc.Update2(True)
                oDoc.Update2(True)
                MessageBox.Show("Đã cập nhật tham số cho Part: " & oPartDoc.DisplayName, "Chỉnh sửa tham số", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Else
                oPartDoc.Update2(True)
                oDoc.Update2(True)
            End If
        End Sub

        ''' <summary>
        ''' Form chỉnh sửa FX Parameters: chỉ sửa Expression, Nominal tự cập nhật.
        ''' Bấm Cancel hoặc đóng Form sẽ khôi phục toàn bộ giá trị ban đầu.
        ''' </summary>
        Private Function ShowParameterEditForm(ByVal oModelParams As ModelParameters, ByVal oPartDoc As PartDocument) As Boolean
            Dim result As Boolean = False

            ' Lưu lại toàn bộ Expression gốc để hoàn tác khi Cancel
            Dim originalExpressions As New List(Of KeyValuePair(Of Parameter, String))()

            For Each oParam As Parameter In oModelParams
                originalExpressions.Add(New KeyValuePair(Of Parameter, String)(oParam, oParam.Expression))
            Next

            Using frm As New Form()
                frm.Text = "Chỉnh sửa FX Parameters - " & oPartDoc.DisplayName
                frm.Size = New Size(820, 560)
                frm.MinimumSize = New Size(680, 440)
                frm.StartPosition = FormStartPosition.CenterScreen
                frm.FormBorderStyle = FormBorderStyle.Sizable
                frm.MaximizeBox = True
                frm.MinimizeBox = True
                frm.ShowInTaskbar = False
                frm.Padding = New Padding(10)
                frm.BackColor = SystemColors.Control

                ' --- PANEL TIÊU ĐỀ HƯỚNG DẪN ---
                Dim pnlTop As New Panel()
                pnlTop.Dock = DockStyle.Top
                pnlTop.Height = 36
                pnlTop.Padding = New Padding(2, 0, 2, 4)

                Dim lblGuide As New Label()
                lblGuide.Dock = DockStyle.Fill
                lblGuide.Text = "Chỉ sửa cột Expression (nhập số hoặc công thức). Bấm OK để lưu, Cancel để hủy toàn bộ thay đổi."
                lblGuide.TextAlign = ContentAlignment.MiddleLeft
                lblGuide.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular)
                pnlTop.Controls.Add(lblGuide)

                ' --- PANEL BỌC BẢNG CÓ VIỀN ---
                Dim pnlGridBorder As New Panel()
                pnlGridBorder.Dock = DockStyle.Fill
                pnlGridBorder.Padding = New Padding(2)
                pnlGridBorder.BorderStyle = BorderStyle.FixedSingle
                pnlGridBorder.BackColor = SystemColors.Window

                Dim dgv As New DataGridView()
                dgv.Dock = DockStyle.Fill
                dgv.BorderStyle = BorderStyle.None
                dgv.BackgroundColor = SystemColors.Window
                dgv.GridColor = SystemColors.ControlDark
                dgv.CellBorderStyle = DataGridViewCellBorderStyle.Single
                dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single
                dgv.AllowUserToAddRows = False
                dgv.AllowUserToDeleteRows = False
                dgv.AllowUserToResizeRows = False
                dgv.RowHeadersVisible = False
                dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dgv.SelectionMode = DataGridViewSelectionMode.CellSelect
                dgv.MultiSelect = False
                dgv.ScrollBars = ScrollBars.Both
                dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
                dgv.EnableHeadersVisualStyles = False

                dgv.ColumnHeadersDefaultCellStyle.BackColor = SystemColors.ControlLight
                dgv.ColumnHeadersDefaultCellStyle.ForeColor = System.Drawing.Color.Black
                dgv.ColumnHeadersDefaultCellStyle.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold)
                dgv.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft

                dgv.DefaultCellStyle.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular)
                dgv.DefaultCellStyle.BackColor = System.Drawing.Color.White
                dgv.DefaultCellStyle.ForeColor = System.Drawing.Color.Black
                dgv.AlternatingRowsDefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(245, 245, 245)

                ' Cột 0: Tên tham số (Chỉ đọc)
                Dim colName As New DataGridViewTextBoxColumn()
                colName.HeaderText = "Parameter Name"
                colName.ReadOnly = True
                colName.FillWeight = 110
                colName.MinimumWidth = 130
                dgv.Columns.Add(colName)

                ' Cột 1: Công thức / Equation (Được phép sửa)
                Dim colExpr As New DataGridViewTextBoxColumn()
                colExpr.HeaderText = "Expression (Equation)"
                colExpr.ReadOnly = False
                colExpr.FillWeight = 180
                colExpr.MinimumWidth = 200
                dgv.Columns.Add(colExpr)

                ' Cột 2: Nominal Value (Không được sửa)
                Dim colValue As New DataGridViewTextBoxColumn()
                colValue.HeaderText = "Nominal Value"
                colValue.ReadOnly = True
                colValue.FillWeight = 100
                colValue.MinimumWidth = 110
                colValue.DefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(235, 235, 235)
                colValue.DefaultCellStyle.ForeColor = System.Drawing.Color.DimGray
                dgv.Columns.Add(colValue)

                ' Đổ dữ liệu ban đầu
                For Each oParam As Parameter In oModelParams
                    Dim rowIndex As Integer = dgv.Rows.Add()
                    dgv.Rows(rowIndex).Tag = oParam
                    dgv.Rows(rowIndex).Cells(0).Value = oParam.Name
                    dgv.Rows(rowIndex).Cells(1).Value = oParam.Expression
                    dgv.Rows(rowIndex).Cells(2).Value = FormatNominal(GetNominalValue(oParam, oPartDoc))
                Next

                ' Sự kiện cập nhật ngay khi sửa xong cột Expression
                AddHandler dgv.CellEndEdit, Sub(s, e)
                                                If isUpdatingGrid Then Return
                                                If e.RowIndex < 0 OrElse e.ColumnIndex <> 1 Then Return

                                                Dim row As DataGridViewRow = dgv.Rows(e.RowIndex)
                                                Dim oParam As Parameter = TryCast(row.Tag, Parameter)
                                                If oParam Is Nothing Then Return

                                                Dim cellVal As Object = row.Cells(1).Value
                                                Dim newStr As String = If(cellVal IsNot Nothing, cellVal.ToString().Trim(), "")

                                                If String.IsNullOrEmpty(newStr) Then
                                                    RefreshGrid(dgv, oPartDoc)
                                                    Return
                                                End If

                                                Try
                                                    isUpdatingGrid = True

                                                    Dim exprToSet As String = newStr
                                                    Dim numTest As Double
                                                    If newStr.Contains(",") AndAlso Double.TryParse(newStr.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, numTest) Then
                                                        exprToSet = newStr.Replace(",", ".")
                                                    End If

                                                    If exprToSet <> oParam.Expression Then
                                                        oParam.Expression = exprToSet
                                                        oPartDoc.Update()
                                                    End If

                                                Catch ex As Exception
                                                    MessageBox.Show("Không thể cập nhật công thức cho tham số " & oParam.Name & ":" & vbCrLf & ex.Message, "Lỗi tham số", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                                                Finally
                                                    isUpdatingGrid = False
                                                    RefreshGrid(dgv, oPartDoc)
                                                End Try
                                            End Sub

                pnlGridBorder.Controls.Add(dgv)

                ' --- PANEL NÚT BẤM DƯỚI CÙNG ---
                Dim pnlBottom As New Panel()
                pnlBottom.Dock = DockStyle.Bottom
                pnlBottom.Height = 48
                pnlBottom.Padding = New Padding(0, 8, 0, 0)

                Dim lblCount As New Label()
                lblCount.Dock = DockStyle.Left
                lblCount.AutoSize = True
                lblCount.Text = "Tổng số Model Parameters: " & oModelParams.Count
                lblCount.TextAlign = ContentAlignment.MiddleLeft
                lblCount.Padding = New Padding(2, 6, 0, 0)
                pnlBottom.Controls.Add(lblCount)

                Dim flpButtons As New FlowLayoutPanel()
                flpButtons.Dock = DockStyle.Right
                flpButtons.FlowDirection = FlowDirection.RightToLeft
                flpButtons.WrapContents = False
                flpButtons.AutoSize = True

                Dim btnCancel As New Button()
                btnCancel.Text = "Cancel"
                btnCancel.Size = New Size(90, 30)
                btnCancel.DialogResult = DialogResult.Cancel
                btnCancel.Margin = New Padding(8, 0, 0, 0)

                Dim btnOK As New Button()
                btnOK.Text = "OK"
                btnOK.Size = New Size(90, 30)
                btnOK.Margin = New Padding(0)
                AddHandler btnOK.Click, Sub(s, e)
                                            If dgv.IsCurrentCellInEditMode Then
                                                dgv.EndEdit()
                                            End If
                                            frm.DialogResult = DialogResult.OK
                                        End Sub

                flpButtons.Controls.Add(btnCancel)
                flpButtons.Controls.Add(btnOK)
                pnlBottom.Controls.Add(flpButtons)

                frm.Controls.Add(pnlGridBorder)
                frm.Controls.Add(pnlTop)
                frm.Controls.Add(pnlBottom)

                frm.AcceptButton = btnOK
                frm.CancelButton = btnCancel

                ' SỬA LỖI: Đổi tên biến cục bộ thành dlgRes để không trùng với enum DialogResult
                Dim dlgRes As DialogResult = frm.ShowDialog()

                If dlgRes = DialogResult.OK Then
                    result = True
                Else
                    ' HỦY BỎ: khôi phục toàn bộ Expression gốc
                    Try
                        dgv.CancelEdit()
                    Catch
                    End Try
                    RollbackChanges(originalExpressions, oPartDoc)
                    result = False
                End If
            End Using

            Return result
        End Function

        ''' <summary>
        ''' Khôi phục toàn bộ Expression về giá trị ban đầu khi người dùng bấm Cancel hoặc đóng Form.
        ''' </summary>
        Private Sub RollbackChanges(ByVal originalExpressions As List(Of KeyValuePair(Of Parameter, String)), ByVal oPartDoc As PartDocument)
            isUpdatingGrid = True
            Try
                For Each kvp In originalExpressions
                    Try
                        If kvp.Key.Expression <> kvp.Value Then
                            kvp.Key.Expression = kvp.Value
                        End If
                    Catch
                    End Try
                Next

                For Each kvp In originalExpressions
                    Try
                        If kvp.Key.Expression <> kvp.Value Then
                            kvp.Key.Expression = kvp.Value
                        End If
                    Catch
                    End Try
                Next

                oPartDoc.Update2(True)
            Catch
            Finally
                isUpdatingGrid = False
            End Try
        End Sub

        ''' <summary>
        ''' Làm mới toàn bộ giá trị trên DataGridView để các tham số phụ thuộc cập nhật ngay.
        ''' </summary>
        Private Sub RefreshGrid(ByVal dgv As DataGridView, ByVal oPartDoc As PartDocument)
            isUpdatingGrid = True
            Try
                For Each row As DataGridViewRow In dgv.Rows
                    Dim oParam As Parameter = TryCast(row.Tag, Parameter)
                    If oParam Is Nothing Then Continue For

                    row.Cells(0).Value = oParam.Name
                    row.Cells(1).Value = oParam.Expression
                    row.Cells(2).Value = FormatNominal(GetNominalValue(oParam, oPartDoc))
                Next
            Finally
                isUpdatingGrid = False
            End Try
        End Sub

        ''' <summary>
        ''' Định dạng số hiển thị cho cột Nominal Value.
        ''' </summary>
        Private Function FormatNominal(ByVal value As Double) As String
            Dim rounded As Double = Math.Round(value, 6)
            Return rounded.ToString("0.######", CultureInfo.InvariantCulture)
        End Function

        ''' <summary>
        ''' Lấy giá trị Nominal theo đơn vị hiển thị của tài liệu (mm, deg, ...).
        ''' </summary>
        Private Function GetNominalValue(ByVal oParam As Parameter, ByVal oPartDoc As PartDocument) As Double
            Dim uom As UnitsOfMeasure = oPartDoc.UnitsOfMeasure

            Select Case oParam.Units
                Case UnitsTypeEnum.kUnitlessUnits
                    Return oParam.Value

                Case UnitsTypeEnum.kMillimeterLengthUnits,
                     UnitsTypeEnum.kCentimeterLengthUnits,
                     UnitsTypeEnum.kMeterLengthUnits,
                     UnitsTypeEnum.kInchLengthUnits,
                     UnitsTypeEnum.kFootLengthUnits,
                     UnitsTypeEnum.kMicronLengthUnits,
                     UnitsTypeEnum.kYardLengthUnits
                    Return uom.ConvertUnits(oParam.Value, UnitsTypeEnum.kCentimeterLengthUnits, uom.LengthUnits)

                Case UnitsTypeEnum.kDegreeAngleUnits,
                     UnitsTypeEnum.kRadianAngleUnits,
                     UnitsTypeEnum.kGradAngleUnits,
                     UnitsTypeEnum.kSteradianAngleUnits
                    Return uom.ConvertUnits(oParam.Value, UnitsTypeEnum.kRadianAngleUnits, uom.AngleUnits)

                Case UnitsTypeEnum.kKilogramMassUnits,
                     UnitsTypeEnum.kGramMassUnits,
                     UnitsTypeEnum.kLbMassMassUnits,
                     UnitsTypeEnum.kOunceMassUnits
                    Return uom.ConvertUnits(oParam.Value, UnitsTypeEnum.kKilogramMassUnits, uom.MassUnits)

                Case Else
                    Return oParam.Value
            End Select
        End Function

    End Module
End Namespace