    <?php
    
    require 'Classes/PHPExcel.php';
    
    $xlsx = new PHPExcel();
    
    $sheet = new PHPExcel_Worksheet();
    $sheet->setTitle('Sheet1');
    $xlsx->addSheet($sheet);
    $sheet->setCellValue('A1', '=SUM(Sheet2!B1:B3)');
    
    $sheet = new PHPExcel_Worksheet();
    $sheet->setTitle('Sheet2');
    $xlsx->addSheet($sheet);
    $sheet->setCellValue('B2', 3);
    
    $objWriter = new PHPExcel_Writer_Excel2007($xlsx);
    $objWriter->setPreCalculateFormulas(true);
    $objWriter->save(__DIR__ . '/test.xlsx');