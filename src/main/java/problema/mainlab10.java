package problema;

import java.io.*;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

class Studenti {
    protected int numarMatricol;
    protected String prenume;
    protected String nume;
    protected String formatieDeStudiu;
    protected double nota;

    public Studenti(int numarMatricol, String prenume, String nume, String formatieDeStudiu, double nota) {
        this.numarMatricol = numarMatricol;
        this.prenume = prenume;
        this.nume = nume;
        this.formatieDeStudiu = formatieDeStudiu;
        this.nota = nota;
    }

    public void setNota(double nota) {
        this.nota = nota;
    }

    public double getNota() {
        return nota;
    }

    @Override
    public String toString() {
        return "Student{" + "id=" + numarMatricol + ", nume='" + nume + '\'' + ", prenume='" + prenume + '\'' + ", grupa='" + formatieDeStudiu + '\'' + ", nota=" + nota + '}';
    }
}

interface IStudentiExport {
    void doExport(List<Studenti> studenti);
}

interface IStudentiImport {
    List<Studenti> doImport();
}

class Exporter {
    void startExport(IStudentiExport strategyInstance, List<Studenti> students) {
        strategyInstance.doExport(students);
    }
}

class Importer {
    List<Studenti> startImport(IStudentiImport strategyInstance) {
        return strategyInstance.doImport();
    }
}

class StudentiInConsola implements IStudentiExport {
    @Override
    public void doExport(List<Studenti> studenti) {
        System.out.println("=== [Consola] Lista de Studenti ===");
        for (Studenti s : studenti) {
            System.out.println(s);
        }
    }
}

class StudentiInFisierText implements IStudentiExport {
    private String fileName;

    public StudentiInFisierText(String fileName) {
        this.fileName = fileName;
    }

    @Override
    public void doExport(List<Studenti> studenti) {
        try (BufferedWriter writer = new BufferedWriter(new FileWriter(fileName))) {
            for (Studenti s : studenti) {
                writer.write(s.numarMatricol + "," + s.prenume + "," + s.nume + "," + s.formatieDeStudiu + "," + s.getNota());
                writer.newLine();
            }
            System.out.println("[TXT] Datele au fost exportate in: " + fileName);
        } catch (IOException e) {
            System.err.println("Eroare la scrierea in fisierul TXT: " + e.getMessage());
        }
    }
}

class StudentiInFisierXlsx implements IStudentiExport {
    private String fileName;

    public StudentiInFisierXlsx(String fileName) {
        this.fileName = fileName;
    }

    @Override
    public void doExport(List<Studenti> studenti) {
        try (Workbook workbook = new XSSFWorkbook();
             FileOutputStream fileOut = new FileOutputStream(fileName)) {

            Sheet sheet = workbook.createSheet("Studenti");
            Row headerRow = sheet.createRow(0);
            headerRow.createCell(0).setCellValue("Numar Matricol");
            headerRow.createCell(1).setCellValue("Prenume");
            headerRow.createCell(2).setCellValue("Nume");
            headerRow.createCell(3).setCellValue("Formatie Studiu");
            headerRow.createCell(4).setCellValue("Nota");

            int rowNum = 1;
            for (Studenti s : studenti) {
                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(s.numarMatricol);
                row.createCell(1).setCellValue(s.prenume);
                row.createCell(2).setCellValue(s.nume);
                row.createCell(3).setCellValue(s.formatieDeStudiu);
                row.createCell(4).setCellValue(s.getNota());
            }

            for (int i = 0; i < 5; i++) {
                sheet.autoSizeColumn(i);
            }

            workbook.write(fileOut);
            System.out.println("[XLSX] Datele au fost exportate cu succes in Excel: " + fileName);

        } catch (IOException e) {
            System.err.println("Eroare la scrierea in fisierul Excel: " + e.getMessage());
        }
    }
}

class StudentiDinFisierText implements IStudentiImport {
    private String fileName;

    public StudentiDinFisierText(String fileName) {
        this.fileName = fileName;
    }

    @Override
    public List<Studenti> doImport() {
        List<Studenti> listaCitita = new ArrayList<>();
        try (BufferedReader reader = new BufferedReader(new FileReader(fileName))) {
            String linie;
            while ((linie = reader.readLine()) != null) {
                String[] date = linie.split(",");
                if (date.length == 5) {
                    int id = Integer.parseInt(date[0].trim());
                    String prenume = date[1].trim();
                    String nume = date[2].trim();
                    String grupa = date[3].trim();
                    double nota = Double.parseDouble(date[4].trim());

                    listaCitita.add(new Studenti(id, prenume, nume, grupa, nota));
                }
            }
            System.out.println("[TXT] Citirea datelor s-a realizat cu succes din: " + fileName);
        } catch (IOException | NumberFormatException e) {
            System.err.println("Eroare la citirea din TXT: " + e.getMessage());
        }
        return listaCitita;
    }
}

class StudentiDinFisierXlsx implements IStudentiImport {
    private String fileName;

    public StudentiDinFisierXlsx(String fileName) {
        this.fileName = fileName;
    }

    @Override
    public List<Studenti> doImport() {
        List<Studenti> listaCitita = new ArrayList<>();
        try (FileInputStream fileIn = new FileInputStream(fileName);
             Workbook workbook = WorkbookFactory.create(fileIn)) {

            Sheet sheet = workbook.getSheetAt(0);
            for (int i = 1; i <= sheet.getLastRowNum(); i++) {
                Row row = sheet.getRow(i);
                if (row == null) continue;

                int id = (int) row.getCell(0).getNumericCellValue();
                String prenume = row.getCell(1).getStringCellValue();
                String nume = row.getCell(2).getStringCellValue();
                String grupa = row.getCell(3).getStringCellValue();
                double nota = row.getCell(4).getNumericCellValue();

                listaCitita.add(new Studenti(id, prenume, nume, grupa, nota));
            }
            System.out.println("[XLSX] Citirea datelor s-a realizat cu succes din: " + fileName);

        } catch (IOException e) {
            System.err.println("Eroare la citirea din fisierul Excel: " + e.getMessage());
        }
        return listaCitita;
    }
}

public class mainlab10 {
    public static void main(String[] args) {

        List<Studenti> listaStudenti = Arrays.asList(
                new Studenti(1025, "Andrei", "Popa", "ISMI41/2", 8.70),
                new Studenti(1024, "Ioan", "Mihalcea", "ISM141/1", 8.90),
                new Studenti(1026, "Anamaria", "Prodan", "TI131/1", 10.0),
                new Studenti(1029, "Bianca", "Popescu", "TI131/1", 10.0),
                new Studenti(1029, "Maria", "Pana", "TI131/2", 4.10),
                new Studenti(1029, "Gabriela", "Mohanu", "TI131/2", 7.33),
                new Studenti(1029, "Marius", "Nasta", "TI131/2", 3.20),
                new Studenti(1029, "Marius", "Nasta", "TI131/1", 5.12),
                new Studenti(1029, "Andrei", "Dobrescu", "TI131/2", 2.22)
        );

        Exporter exporter = new Exporter();

        IStudentiExport consola = new StudentiInConsola();
        exporter.startExport(consola, listaStudenti);

        String fisierTxt = "studentiStrategyText.txt";
        IStudentiExport txtExport = new StudentiInFisierText(fisierTxt);
        exporter.startExport(txtExport, listaStudenti);

        String fisierExcel = "studentiStrategyExcel.xlsx";
        IStudentiExport excelExport = new StudentiInFisierXlsx(fisierExcel);
        exporter.startExport(excelExport, listaStudenti);

        System.out.println("\n--- TESTARE CITIRE (STRATEGY IMPORT) ---");
        Importer importer = new Importer();

        IStudentiImport txtImport = new StudentiDinFisierText(fisierTxt);
        List<Studenti> rezultateCitireTxt = importer.startImport(txtImport);
        System.out.println("Studentii incarcati din fisierul TXT:");
        for (Studenti s : rezultateCitireTxt) {
            System.out.println(s);
        }

        IStudentiImport excelImport = new StudentiDinFisierXlsx(fisierExcel);
        List<Studenti> rezultateCitireXlsx = importer.startImport(excelImport);
        System.out.println("Studentii incarcati din fisierul XLSX:");
        for (Studenti s : rezultateCitireXlsx) {
            System.out.println(s);
        }
    }
}