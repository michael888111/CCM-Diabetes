using AxenitaDiabetes_HKL.Class;
using AxenitaDiabetes_HKL.ViewModel;
using System;
using System.ComponentModel;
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
            ClassPointer.w100 = this;
            InitializeComponent();
        }

        private void ButtonHKL_Click(object sender, RoutedEventArgs e)
        {
            var backgroundworker = new BackgroundWorker();
            backgroundworker.DoWork += ProcessHKLData;
            backgroundworker.RunWorkerAsync();
        }

        private void ButtonDiabetes_Click(object sender, RoutedEventArgs e)
        {
            var backgroundworker = new BackgroundWorker();
            backgroundworker.DoWork += ProcessDiabetesData;
            backgroundworker.RunWorkerAsync();
        }
        public void UpdateLabelContent(string newContent)
        {
            var newMsg = DateTime.Now + " : " + currentStandort + " : " + newContent + Environment.NewLine;
            msgStatus = newMsg + msgStatus;
            Dispatcher.Invoke(new UpdateLabelDelegate(this.labelStatus.SetValue), DispatcherPriority.Background, ContentProperty, msgStatus);
        }

        private void ProcessDiabetesData(object sender, DoWorkEventArgs e)  // --> Diabetes aufrufen
        {
            currentStandort = "Wil";  
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelDiabetes.GetDataCreateExcel(currentStandort, 2021);
            ClassPointer.w100.UpdateLabelContent("End");

            currentStandort = "Kloten";
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelDiabetes.GetDataCreateExcel(currentStandort, 2021);  //Klasse CreateExcel aufrufen (Excel-Blatt)
            ClassPointer.w100.UpdateLabelContent("End");


        }
        private void ProcessHKLData(object sender, DoWorkEventArgs e) // --> HKL
        {
            currentStandort = "Wattwil";
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelHKL.GetDataCreateExcel(currentStandort, 2021);
            ClassPointer.w100.UpdateLabelContent("End");

            currentStandort = "Wil";
            ClassPointer.w100.UpdateLabelContent("Start");
            ClassCreateExcelHKL.GetDataCreateExcel(currentStandort, 2021);
            ClassPointer.w100.UpdateLabelContent("End");

        }

    }
}
