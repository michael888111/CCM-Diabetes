using AxenitaDiabetes_HKL.Class;
using AxenitaDiabetes_HKL.Models;
using AxenitaDiabetes_HKL.ViewModel;
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Threading;

namespace AxenitaDiabetes_HKL.Windows
{
    /// <summary>
    /// Interaktionslogik für W100Main.xaml
    /// </summary>
    public partial class W100Main : Window
    {
        private delegate void UpdateLabelDelegate(DependencyProperty dp, object value);
        private string currentStandort;
        private string msgStatus;
        public W100Main()
        {
            Debug.WriteLine("Test");
            ClassPointer.w100 = this;
            InitializeComponent();
            Zentrum.ItemsSource = ClassCreateExcelDiabetes.GetAllCenters().OrderBy(s => s).ToList();

        }

        private void ButtonHKL_Click(object sender, RoutedEventArgs e)
        {
            if (Zentrum.SelectedItem is null)
            {
                MessageBox.Show("Zentrum muss selektiert werden.");
                return; // dann geht es hier nicht weiter - die Methode wird als abgeschlossen betrachtet.
            }
            string selectedCenter = Zentrum.SelectedItem.ToString();

            int jahr;
            if (!int.TryParse(Jahr.Text, out jahr))  //! --> if not
            {
                jahr = DateTime.Now.Year;  //wenn die Eingabe falsch ist, dann vom aktuellen Datum das Jahr nehmen!
            }
            var backgroundworker = new BackgroundWorker();
            backgroundworker.DoWork += ProcessHKLData;
            //backgroundworker.RunWorkerAsync();
            backgroundworker.RunWorkerAsync(argument: new YearCenterModel { Year = jahr, Center = selectedCenter });

        }

        private void ButtonDiabetes_Click(object sender, RoutedEventArgs e)
        {
            if (Zentrum.SelectedItem is null)
            {
                MessageBox.Show("Zentrum muss selektiert werden.");
                return; // dann geht es hier nicht weiter - die Methode wird als abgeschlossen betrachtet.
            }
            string selectedCenter = Zentrum.SelectedItem.ToString(); //es ist ein Objekt --> daher ToString definieren da wir hier den Namen benötigen
            //var jahr = Jahr.Text;
            int jahr;
            if (!int.TryParse(Jahr.Text, out jahr))  //! --> if not
            {
                jahr = DateTime.Now.Year;  //wenn die Eingabe falsch ist, dann vom aktuellen Datum das Jahr nehmen!
            }
            var backgroundworker = new BackgroundWorker();
            backgroundworker.DoWork += ProcessDiabetesData;
            backgroundworker.RunWorkerAsync(argument: new YearCenterModel { Year = jahr, Center = selectedCenter });
        }
        public void UpdateLabelContent(string newContent)
        {
            var newMsg = DateTime.Now + " : " + currentStandort + " : " + newContent + Environment.NewLine;
            msgStatus = newMsg + msgStatus;
            Dispatcher.Invoke(new UpdateLabelDelegate(this.labelStatus.SetValue), DispatcherPriority.Background, ContentProperty, msgStatus);
        }

        private void ProcessDiabetesData(object sender, DoWorkEventArgs e)  // --> Diabetes aufrufen
        {
            var model = (YearCenterModel)e.Argument;  //Argument = property
                                                      //   currentStandort = "Wil";  
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelDiabetes.GetDataCreateExcel(model.Center, model.Year);
            ClassPointer.w100.UpdateLabelContent("End");

            //<<<<<<< Updated upstream
            /*
            currentStandort = "Kloten";
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelDiabetes.GetDataCreateExcel(currentStandort, jahr);  //Klasse CreateExcel aufrufen (Excel-Blatt)
=======
            //currentStandort = "Kloten";
            currentStandort = "Schaffhausen";  // auf SH gesetzt
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelDiabetes.GetDataCreateExcel(currentStandort, 2022);  //auf 2022 gesetzt
>>>>>>> Stashed changes
            ClassPointer.w100.UpdateLabelContent("End");
            */

        }
        private void ProcessHKLData(object sender, DoWorkEventArgs e) // --> HKL
        {


            var model = (YearCenterModel)e.Argument;  //Argument = property
                                                      //   currentStandort = "Wil";  
            currentStandort = model.Center;
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelHKL.GetDataCreateExcel(model.Center, model.Year);
            ClassPointer.w100.UpdateLabelContent("End");
            /*
                        var jahr = (int)e.Argument;  //Argument = property
                        currentStandort = "Wattwil";
                        ClassPointer.w100.UpdateLabelContent("Start");
                        ClassCreateExcelHKL.GetDataCreateExcel(currentStandort, jahr);
                        ClassPointer.w100.UpdateLabelContent("End");

                        currentStandort = "Wil";
                        ClassPointer.w100.UpdateLabelContent("Start");
                        ClassCreateExcelHKL.GetDataCreateExcel(currentStandort, jahr);
                        ClassPointer.w100.UpdateLabelContent("End");
            */
        }

        private void Zentrum_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {

        }
    }
}
