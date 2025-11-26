using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;
using Excel = Microsoft.Office.Interop.Excel;

namespace WindowsFormsApp1
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            var s = chart1.Series[0];
            s.ChartType = SeriesChartType.Pie;
            s.IsValueShownAsLabel = false;
            s["PieLabelStyle"] = "Disabled";

            chart2.Series[0]["PieLabelStyle"] = "Disabled";

            // Ajout des données
            //s.Points.AddXY("Rouge", 40);
            //s.Points.AddXY("Bleu", 25);
            //s.Points.AddXY("Vert", 20);
            //s.Points.AddXY("Jaune", 30);

            // Changer la couleur des points
            //s.Points[0].Color = Color.Red;
            //s.Points[1].Color = Color.Blue;
            //s.Points[2].Color = Color.Green;
            //s.Points[3].Color = Color.Yellow;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            var s1 = chart1.Series[0];
            var s2 = chart2.Series[0];
            var s3 = chart3.Series[0];
            var s4 = chart4.Series[0];
            var s5 = chart5.Series[0];
            var s6 = chart6.Series[0];
            var s7 = chart7.Series[0];
            s1.Points.Clear();
            s2.Points.Clear();
            s3.Points.Clear();
            s4.Points.Clear();
            s5.Points.Clear();
            s6.Points.Clear();
            s7.Points.Clear();
            string filePath = @"C:\projets\test\testPie.xlsx"; // 🔹 chemin du fichier Excel

            if (!System.IO.File.Exists(filePath))
            {
                MessageBox.Show($"Fichier introuvable : {filePath}", "Erreur", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range usedRange = null;

            try
            {
                excelApp = new Excel.Application();
                workbook = excelApp.Workbooks.Open(filePath);
                worksheet = workbook.Sheets[1]; // première feuille

                // Récupère la plage utilisée
                usedRange = worksheet.UsedRange;

                // Nombre total de lignes utilisées
                //int totalRows = usedRange.Rows.Count;
                int totalRows = 5;

                // Parcours de toute la colonne A (colonne 1)
                for (int i = 1; i <= totalRows; i++)
                {
                    var value1 = (worksheet.Cells[i, 1] as Excel.Range).Value;
                    var value2 = (worksheet.Cells[i, 2] as Excel.Range).Value;
                    string value = "";
                    string value_2 = "";

                    if (value1 != null)
                    {
                        value += value1.ToString() + " (" + value2 + ")";
                    }

                    if (value != null)
                    {
                        s1.Points.AddXY(value, value2);
                        s2.Points.AddXY(value, value2);
                        s3.Points.AddXY(value, value2);
                        s4.Points.AddXY(value, value2);
                        s5.Points.AddXY(value, value2);
                        s6.Points.AddXY(value, value2);
                        s7.Points.AddXY(value, value2);
                    }
                }

                foreach (var p in s1.Points)
                {
                    p.Label = "";
                }

                var s80 = chart8.Series[0];
                var s81 = chart8.Series[1];
                var s82 = chart8.Series[2];
                s80.Points.Clear();
                s81.Points.Clear();
                s82.Points.Clear();


                int base_ = 6;
                int derniere = 8;
                //int[] value1;
                for (int i = 6;i <= derniere; i++)
                {
                    int range = 0;
                    for (int col = usedRange.Columns.Count; col >= 1; col--)
                    {
                        var val = (worksheet.Cells[i, col] as Excel.Range).Value;
                        if (val != null)
                        {
                            range = col;
                            break;
                        }
                    }
                    int[] value1 = new int[range];
                    Console.WriteLine(chart8.Series.Count);
                    for (int y = 2; y <= range; y++)
                    {
                        //value1[y] = (worksheet.Cells[i, 1] as Excel.Range).Value;
                        var valX = (worksheet.Cells[i, 1] as Excel.Range).Value; // étiquette ou catégorie
                        var valY = (worksheet.Cells[i, y] as Excel.Range).Value; // valeur correspondante
                        //MessageBox.Show(val1 + " " + val2);
                        Console.WriteLine(i + " " + (i-5) + " " + valX + " " + valY);
                        chart8.Series[i - 6].Points.AddXY(valX, valY);
                    }
                    //chart8.Series[i - 5].Points.AddXY(value1, value1);
                }
                foreach (var p in s80.Points)
                {
                    p.Label = "";
                }
                foreach (var p in s81.Points)
                {
                    p.Label = "";
                }
                foreach (var p in s82.Points)
                {
                    p.Label = "";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Erreur : " + ex.Message + "\n\n" + ex.StackTrace);
            }
            finally
            {
                // 🔹 Libération des objets COM
                if (workbook != null)
                {
                    workbook.Close(false);
                    Marshal.ReleaseComObject(workbook);
                }

                if (worksheet != null)
                    Marshal.ReleaseComObject(worksheet);

                if (excelApp != null)
                {
                    excelApp.Quit();
                    Marshal.ReleaseComObject(excelApp);
                }

                workbook = null;
                worksheet = null;
                excelApp = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
    }
}
