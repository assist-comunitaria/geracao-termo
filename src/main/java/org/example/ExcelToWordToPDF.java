import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.docx4j.XmlUtils;
import org.docx4j.openpackaging.exceptions.Docx4JException;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.WordprocessingML.MainDocumentPart;
import org.docx4j.wml.*;
import org.jodconverter.local.JodConverter;
import org.jodconverter.local.office.LocalOfficeManager;

import javax.swing.*;
import javax.xml.bind.JAXBElement;
import java.io.File;
import java.io.FileInputStream;
import java.math.BigInteger;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.text.DecimalFormat;
import java.util.List;
import org.apache.poi.ss.usermodel.DataFormatter;


public class ExcelToWordToPDF {

    public static void main(String[] args) {
        String excelFilePath = "C:\\Users\\melissasilva\\Documents\\Termo-de-filiacao\\Base de Dados - Planilha de Termo Filiacao.xlsx";
        String wordTemplatePath = "C:\\Users\\melissasilva\\Documents\\Termo-de-filiacao\\Modelo Termo filiacao.docx";
        String outputFolderPath = "C:\\Users\\melissasilva\\Documents\\Termo-de-filiacao\\Termos-pdf\\";
        int count = 0;

        DataFormatter formatter = new DataFormatter();

        try {
            // Ler a planilha Excel
            FileInputStream excelFile = new FileInputStream(excelFilePath);
            Workbook workbook = new XSSFWorkbook(excelFile);
            Sheet sheet = workbook.getSheetAt(0);

            // Iterar pelas linhas da planilha
            for (Row row : sheet) {
                if (row.getRowNum() != 0) {
                    String nome = row.getCell(0).getStringCellValue();
                    String nacionalidade = row.getCell(1).getStringCellValue();
                    String estadoCivil = row.getCell(2).getStringCellValue();
                    String missionario = row.getCell(3).getStringCellValue();
                    String inscricao = row.getCell(4).getStringCellValue();
                    String cpf = formatarCPF(getStringValue(row.getCell(5),"CPF"));
                    String email = row.getCell(6).getStringCellValue();
                    String dataPrimeiraPromessas = formatter.formatCellValue(row.getCell(7));

                    if (nome.isEmpty()){
                        break;
                    }
                    // Gera o nome do arquivo com base no CPF (ou outro identificador)
                    String outputDocxPath = outputFolderPath + nome + "_"  + "_temp.docx";
                    String outputPdfPath = outputFolderPath + nome + "_" + "_Termo_de_Filiacao_ComunidadeShalom_ComunidadeVida" + ".pdf";

                    // Substitui placeholders e salva o arquivo .docx
                    replacePlaceholdersAndSave(wordTemplatePath, outputDocxPath, nome, nacionalidade, estadoCivil, missionario, inscricao,
                            cpf, email, dataPrimeiraPromessas);

                    // Converte o .docx para PDF usando JODConverter
                    convertWordToPDF(outputDocxPath, outputPdfPath);

                    //Deletar o arquivo Word temporário
                    Files.delete(Paths.get(outputDocxPath));
                    if (outputPdfPath != null){
                        count++;
                    }
                }
            }
            JOptionPane.showMessageDialog(null,
                    "Geração de " + count + " arquivos concluída.",
                    "Concluído",
                    JOptionPane.INFORMATION_MESSAGE);

            //System.out.println("Geração de "+count+" arquivos concluída.");
            workbook.close();
            excelFile.close();

        } catch (Exception e) {
            e.printStackTrace();
            JOptionPane.showMessageDialog(null,
                    "Ocorreu um erro: " + e.getMessage(),
                    "Erro",
                    JOptionPane.ERROR_MESSAGE);
        }
    }


    private static void replacePlaceholdersAndSave(
            String wordTemplatePath, String outputDocxPath, String nome, String nacionalidade, String estadoCivil, String missionario, String inscricao, String cpf, String email, String dataPrimeiraPromessas
    ) throws Docx4JException {
        // Criar um novo documento Word a partir do modelo
        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(new File(wordTemplatePath));
        MainDocumentPart documentPart = wordMLPackage.getMainDocumentPart();

        // Substituir os placeholders no modelo
        replacePlaceholdersInDocument(documentPart, "[NOME]", nome);
        replacePlaceholdersInDocument(documentPart, "[NACIONALIDADE]", nacionalidade);
        replacePlaceholdersInDocument(documentPart, "[ESTADO-CIVIL]", estadoCivil);
        replacePlaceholdersInDocument(documentPart, "[MISSIONARIO]", missionario);
        replacePlaceholdersInDocument(documentPart, "[INSCRITO]", inscricao);
        replacePlaceholdersInDocument(documentPart, "[CPF]", cpf);
        replacePlaceholdersInDocument(documentPart, "[EMAIL]", email);
        replacePlaceholdersInDocument(documentPart, "[DATA-PRIMEIRAS-PROMESSAS]", dataPrimeiraPromessas);


        // Salva o documento preenchido
        wordMLPackage.save(new File(outputDocxPath));
    }

    private static void replacePlaceholdersInDocument(MainDocumentPart documentPart, String placeholder, String value) {
        List<Object> elements = documentPart.getContent();
        for (Object element : elements) {
            replacePlaceholder(element, placeholder, value);
        }
    }

    private static void replacePlaceholder(Object obj, String placeholder, String value) {
        if (obj instanceof JAXBElement) {
            obj = ((JAXBElement<?>) obj).getValue();
        }

        if (obj instanceof P) {
            P paragraph = (P) obj;

            // Colocamos o try-catch aqui para resolver o erro do compilador
            try {
                // Transforma o parágrafo inteiro em string XML
                String xmlContent = XmlUtils.marshaltoString(paragraph);

                if (xmlContent.contains(placeholder)) {
                    // Faz o replace direto no XML
                    String updatedXml = xmlContent.replace(placeholder, value);
                    // Reconstrói o objeto do parágrafo
                    P updatedParagraph = (P) XmlUtils.unmarshalString(updatedXml);

                    // Atualiza o conteúdo do parágrafo original
                    paragraph.getContent().clear();
                    paragraph.getContent().addAll(updatedParagraph.getContent());
                }
            } catch (javax.xml.bind.JAXBException e) {
                System.err.println("Erro ao processar o XML do parágrafo para o placeholder " + placeholder);
                e.printStackTrace();
            }

        } else if (obj instanceof Tbl) {
            Tbl table = (Tbl) obj;
            for (Object o : table.getContent()) {
                replacePlaceholder(o, placeholder, value);
            }
        } else if (obj instanceof Tr) {
            Tr tableRow = (Tr) obj;
            for (Object o : tableRow.getContent()) {
                replacePlaceholder(o, placeholder, value);
            }
        } else if (obj instanceof Tc) {
            Tc tableCell = (Tc) obj;
            for (Object o : tableCell.getContent()) {
                replacePlaceholder(o, placeholder, value);
            }
        } else if (obj instanceof Body) {
            Body body = (Body) obj;
            for (Object o : body.getContent()) {
                replacePlaceholder(o, placeholder, value);
            }
        }
    }

    private static String getStringValue(Cell cell, String tipo) {
        if (cell == null) {
            return ""; // Retorna vazio se a célula for nula
        }
        DataFormatter formatter = new DataFormatter();

        switch (cell.getCellType()) {
            case STRING:
                return cell.getStringCellValue().trim();

            case NUMERIC:
                if (tipo != "MOEDA") {
                    if (cell.getNumericCellValue() == 0) {
                        return "";
                    } else {
                        return formatter.formatCellValue(cell);
                    }
                } else {
                    if ("MOEDA".equals(tipo)) {
                        String valorFormatado = formatter.formatCellValue(cell);
                        double valor = cell.getNumericCellValue();
                        valorFormatado = formatarDinheiro(valor);
                        return valorFormatado;
                    }
                }

            case BLANK:
                return ""; // Retorna vazio para células em branco

            default:
                System.out.println("Tipo de célula não tratado: " + cell.getCellType());
                return "";
        }
    }

    private static void convertWordToPDF(String wordFilePath, String pdfFilePath) {
        // Configura o LibreOffice
        var officeManager = LocalOfficeManager.builder().install().build();

        try {
            officeManager.start();

            File inputFile = new File(wordFilePath);
            File outputFile = new File(pdfFilePath);

            // Converte usando JODConverter e LibreOffice
            JodConverter.convert(inputFile).to(outputFile).execute();
        } catch (Exception e) {
            e.printStackTrace();
        } finally {
            try {
                officeManager.stop();
            } catch (Exception e) {
                e.printStackTrace();
            }
        }
    }

    private static String formatarCPF(String cpfNumeros) {
        if (cpfNumeros.isEmpty()){
            return "";
        }
        DataFormatter formatter = new DataFormatter();
        // Remove qualquer caractere que não seja dígito
        cpfNumeros = cpfNumeros.replaceAll("[^\\d]", "");

        // Adiciona zeros à esquerda, se necessário, para garantir 11 dígitos
        cpfNumeros = String.format("%011d", new BigInteger(cpfNumeros));

        // Aplica a formatação no padrão ###.###.###-##
        return cpfNumeros.replaceFirst("(\\d{3})(\\d{3})(\\d{3})(\\d{2})", "$1.$2.$3-$4");
    }

    static String formatarDinheiro(double valor) {
        // Define o padrão de formatação para o estilo "0.000,00"
        DecimalFormat formatoMonetario = new DecimalFormat("R$ #,##0.00");
        return formatoMonetario.format(valor);
    }
}


