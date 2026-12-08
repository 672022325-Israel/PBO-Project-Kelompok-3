/*
 * Click nbfs://nbhost/SystemFileSystem/Templates/Licenses/license-default.txt to change this license
 * Click nbfs://nbhost/SystemFileSystem/Templates/Classes/Class.java to edit this template
 */

package todolist;

import com.itextpdf.text.Document;
import com.itextpdf.text.Element;
import com.itextpdf.text.Font;
import com.itextpdf.text.Paragraph;
import com.itextpdf.text.Phrase;
import com.itextpdf.text.pdf.PdfPCell; 
import com.itextpdf.text.pdf.PdfPTable;
import com.itextpdf.text.pdf.PdfWriter;
import java.io.File;
import java.io.FileOutputStream;
import java.time.format.DateTimeFormatter;
import java.util.List;
import jxl.Workbook;
import jxl.write.Label;
import jxl.write.WritableSheet;
import jxl.write.WritableWorkbook;

public class ExportManager {

    private static final DateTimeFormatter FORMATTER = DateTimeFormatter.ofPattern("dd-MM-yyyy HH:mm");

    // 1. FITUR EXPORT KE PDF
    public static void exportToPDF(List<Task> tasks, String filePath) throws Exception {
        if (!filePath.toLowerCase().endsWith(".pdf")) {
            filePath += ".pdf";
        }

        Document document = new Document();
        PdfWriter.getInstance(document, new FileOutputStream(filePath));
        document.open();

        // Judul Dokumen
        Font titleFont = new Font(Font.FontFamily.HELVETICA, 16, Font.BOLD);
        Paragraph title = new Paragraph("DAFTAR TO-DO LIST", titleFont);
        title.setAlignment(Element.ALIGN_CENTER);
        document.add(title);
        document.add(new Paragraph(" "));

        // Tabel dengan 5 kolom sesuai atribut Task.java
        PdfPTable table = new PdfPTable(5);
        table.setWidthPercentage(100);
        table.setWidths(new float[]{1.5f, 3f, 4f, 2.5f, 2f});

        String[] headers = {"ID", "Judul Tugas", "Deskripsi", "Due Date", "Status"};
        Font headerFont = new Font(Font.FontFamily.HELVETICA, 11, Font.BOLD);
        for (String h : headers) {
            PdfPCell cell = new PdfPCell(new Phrase(h, headerFont));
            cell.setHorizontalAlignment(Element.ALIGN_CENTER);
            table.addCell(cell);
        }

        // Mengisi data dari List<Task>
        for (Task t : tasks) {
            table.addCell(t.getIdTask() != null ? t.getIdTask() : "-");
            table.addCell(t.getTitle() != null ? t.getTitle() : "-");
            table.addCell(t.getDescription() != null ? t.getDescription() : "-");
            
            String dueDateStr = (t.getDueDate() != null) ? t.getDueDate().format(FORMATTER) : "-";
            table.addCell(dueDateStr);
            
            String statusStr = (t.getStatus() != null) ? t.getStatus().toString() : "-";
            table.addCell(statusStr);
        }

        document.add(table);
        document.close();
    }

    //
    //2. FITUR EXPORT KE EXCEL (.xls)
    public static void exportToExcel(List<Task> tasks, String filePath) throws Exception {
        if (!filePath.toLowerCase().endsWith(".xls")) {
            filePath += ".xls";
        }

        WritableWorkbook workbook = Workbook.createWorkbook(new File(filePath));
        WritableSheet sheet = workbook.createSheet("Todo List", 0);

        // Header Kolom
        String[] headers = {"ID Task", "Judul Tugas", "Deskripsi", "Due Date", "Status"};
        for (int col = 0; col < headers.length; col++) {
            sheet.addCell(new Label(col, 0, headers[col]));
        }

        // Mengisi baris data
        int row = 1;
        for (Task t : tasks) {
            sheet.addCell(new Label(0, row, t.getIdTask() != null ? t.getIdTask() : "-"));
            sheet.addCell(new Label(1, row, t.getTitle() != null ? t.getTitle() : "-"));
            sheet.addCell(new Label(2, row, t.getDescription() != null ? t.getDescription() : "-"));
            
            String dueDateStr = (t.getDueDate() != null) ? t.getDueDate().format(FORMATTER) : "-";
            sheet.addCell(new Label(3, row, dueDateStr));
            
            String statusStr = (t.getStatus() != null) ? t.getStatus().toString() : "-";
            sheet.addCell(new Label(4, row, statusStr));
            row++;
        }

        workbook.write();
        workbook.close();
    }
}