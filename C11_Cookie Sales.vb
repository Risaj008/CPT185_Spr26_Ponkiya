Option Explicit On
Option Strict On
Option Infer On

Imports System.Data
Imports System.Data.SqlClient
Imports System.IO
Imports System.Windows.Forms

Public Partial Class MainForm

    Private Const DatabaseName As String = "Cookies"
    Private ReadOnly CookiesDataSet As New DataSet("CookiesDataSet")
    Private ReadOnly SalesBindingSource As New BindingSource()
    Private DatabasePath As String
    Private DatabaseConnectionString As String

    Private Sub MainForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            DatabasePath = Path.Combine(Path.GetFullPath(Path.Combine(Application.StartupPath, "..", "..")), "Cookies.mdf")
            EnsureDatabaseExists()
            DatabaseConnectionString = BuildDatabaseConnectionString()
            LoadSalesData()
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub EnsureDatabaseExists()
        If Not File.Exists(DatabasePath) Then
            Dim logFilePath As String = Path.ChangeExtension(DatabasePath, ".ldf")
            Dim masterConnectionString As String =
                "Data Source=(LocalDB)\MSSQLLocalDB;Initial Catalog=master;Integrated Security=True;Connect Timeout=30"
            Dim createDatabaseSql As String =
                "CREATE DATABASE [Cookies] ON PRIMARY " &
                "(NAME = N'Cookies', FILENAME = N'" & DatabasePath.Replace("'", "''") & "') " &
                "LOG ON (NAME = N'Cookies_log', FILENAME = N'" & logFilePath.Replace("'", "''") & "')"

            Using masterConnection As New SqlConnection(masterConnectionString)
                masterConnection.Open()
                Using createDatabaseCommand As New SqlCommand(createDatabaseSql, masterConnection)
                    createDatabaseCommand.ExecuteNonQuery()
                End Using
            End Using
        End If

        DatabaseConnectionString = BuildDatabaseConnectionString()

        Using databaseConnection As New SqlConnection(DatabaseConnectionString)
            databaseConnection.Open()

            Dim createTableSql As String =
                "IF OBJECT_ID(N'dbo.Sales', N'U') IS NULL " &
                "BEGIN " &
                "CREATE TABLE dbo.Sales (" &
                "[Week] INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Sales PRIMARY KEY, " &
                "[ChocolateChip] INT NOT NULL, " &
                "[PeanutButter] INT NOT NULL, " &
                "[PecanSandies] INT NOT NULL) " &
                "INSERT INTO dbo.Sales ([ChocolateChip], [PeanutButter], [PecanSandies]) VALUES " &
                "(205, 150, 75), (185, 170, 100), (165, 160, 120), (150, 112, 76) " &
                "END"

            Using createTableCommand As New SqlCommand(createTableSql, databaseConnection)
                createTableCommand.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Private Function BuildDatabaseConnectionString() As String
        Dim connectionSettings As New SqlConnectionStringBuilder()
        connectionSettings.DataSource = "(LocalDB)\MSSQLLocalDB"
        connectionSettings.AttachDBFilename = DatabasePath
        connectionSettings.InitialCatalog = DatabaseName
        connectionSettings.IntegratedSecurity = True
        connectionSettings.ConnectTimeout = 30
        Return connectionSettings.ConnectionString
    End Function

    Private Sub LoadSalesData()
        CookiesDataSet.Clear()
        CookiesDataSet.Tables.Clear()

        Dim selectSql As String =
            "SELECT [Week], [ChocolateChip], [PeanutButter], [PecanSandies] " &
            "FROM dbo.Sales ORDER BY [Week]"

        Using salesAdapter As New SqlDataAdapter(selectSql, DatabaseConnectionString)
            salesAdapter.MissingSchemaAction = MissingSchemaAction.AddWithKey
            salesAdapter.Fill(CookiesDataSet, "Sales")
        End Using

        Dim salesTable As DataTable = CookiesDataSet.Tables("Sales")
        salesTable.PrimaryKey = New DataColumn() {salesTable.Columns("Week")}
        salesTable.Columns("Week").AutoIncrement = True
        salesTable.Columns("Week").AutoIncrementSeed = -1
        salesTable.Columns("Week").AutoIncrementStep = -1
        salesTable.Columns("ChocolateChip").DefaultValue = 0
        salesTable.Columns("PeanutButter").DefaultValue = 0
        salesTable.Columns("PecanSandies").DefaultValue = 0

        SalesBindingSource.DataSource = CookiesDataSet
        SalesBindingSource.DataMember = "Sales"
        SalesDataGridView.DataSource = SalesBindingSource
        SalesBindingNavigator.BindingSource = SalesBindingSource

        SalesDataGridView.AutoGenerateColumns = True
        SalesDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        SalesDataGridView.AllowUserToAddRows = True
        SalesDataGridView.AllowUserToDeleteRows = True
        SalesDataGridView.AllowUserToOrderColumns = False
        SalesDataGridView.Columns("Week").HeaderText = "Week"
        SalesDataGridView.Columns("Week").ReadOnly = True
        SalesDataGridView.Columns("Week").AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells
        SalesDataGridView.Columns("ChocolateChip").HeaderText = "Chocolate Chip"
        SalesDataGridView.Columns("PeanutButter").HeaderText = "Peanut Butter"
        SalesDataGridView.Columns("PecanSandies").HeaderText = "Pecan Sandies"
    End Sub

    Private Sub SalesBindingNavigatorSaveItem_Click(sender As Object, e As EventArgs) Handles SalesBindingNavigatorSaveItem.Click
        Try
            Me.Validate()
            SalesBindingSource.EndEdit()
            SalesDataGridView.EndEdit()

            Using databaseConnection As New SqlConnection(DatabaseConnectionString)
                databaseConnection.Open()

                Using transaction As SqlTransaction = databaseConnection.BeginTransaction()
                    For Each salesRow As DataRow In CookiesDataSet.Tables("Sales").Rows
                        Select Case salesRow.RowState
                            Case DataRowState.Added
                                Using insertCommand As New SqlCommand(
                                    "INSERT INTO dbo.Sales ([ChocolateChip], [PeanutButter], [PecanSandies]) " &
                                    "OUTPUT INSERTED.[Week] VALUES (@ChocolateChip, @PeanutButter, @PecanSandies)",
                                    databaseConnection, transaction)
                                    AddCookieParameters(insertCommand, salesRow)
                                    salesRow("Week") = CInt(insertCommand.ExecuteScalar())
                                End Using
                            Case DataRowState.Modified
                                Using updateCommand As New SqlCommand(
                                    "UPDATE dbo.Sales SET [ChocolateChip] = @ChocolateChip, " &
                                    "[PeanutButter] = @PeanutButter, [PecanSandies] = @PecanSandies " &
                                    "WHERE [Week] = @Week", databaseConnection, transaction)
                                    AddCookieParameters(updateCommand, salesRow)
                                    updateCommand.Parameters.AddWithValue("@Week", CInt(salesRow("Week")))
                                    updateCommand.ExecuteNonQuery()
                                End Using
                            Case DataRowState.Deleted
                                Using deleteCommand As New SqlCommand(
                                    "DELETE FROM dbo.Sales WHERE [Week] = @Week", databaseConnection, transaction)
                                    deleteCommand.Parameters.AddWithValue("@Week", CInt(salesRow("Week", DataRowVersion.Original)))
                                    deleteCommand.ExecuteNonQuery()
                                End Using
                        End Select
                    Next

                    transaction.Commit()
                End Using
            End Using

            LoadSalesData()
        Catch ex As Exception
            MessageBox.Show(ex.Message, "Save Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub AddCookieParameters(command As SqlCommand, salesRow As DataRow)
        command.Parameters.AddWithValue("@ChocolateChip", CInt(salesRow("ChocolateChip")))
        command.Parameters.AddWithValue("@PeanutButter", CInt(salesRow("PeanutButter")))
        command.Parameters.AddWithValue("@PecanSandies", CInt(salesRow("PecanSandies")))
    End Sub

End Class
