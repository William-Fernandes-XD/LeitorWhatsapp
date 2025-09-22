package main.auxiliares;

import java.io.BufferedReader;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStreamReader;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class LeitorTxt {

	public LeitorTxt(String caminho) {
		
		try(BufferedReader reader = new BufferedReader(new InputStreamReader(new FileInputStream(caminho), "UTF-8"))){
			
			List<String> builderSS = new ArrayList<>();
			List<String> listaMotivos = new ArrayList<>();
			
			String linha;
			
			while((linha = reader.readLine()) != null) {
				
				if(linha.contains("SS") && (linha.contains("atribuir") || linha.contains("alocar"))) {
					
					builderSS.add(linha);
					
					reader.mark(1000000);
					
					for(int i = 0; i < 15; i++) {
						
						String linha2 = reader.readLine();
						
						linha2 = linha2.toUpperCase().replaceAll(".*\\(\\s*X\\s*\\)", "(X)").trim();
						
						if(linha2.contains("(X)")) {
							
							listaMotivos.add(linha2.toUpperCase());
						}
					}
					
					reader.reset();
				}
			}
			
			// Contem dos motivos
			
			Map<String, Integer> contagem = new HashMap<String, Integer>();
			
			for (String motivo : listaMotivos) {
				
				contagem.put(motivo.toUpperCase(), contagem.getOrDefault(motivo.toUpperCase(), 0) + 1);
			}
			
			for(Map.Entry<String, Integer> entry : contagem.entrySet()) {
				System.out.println(entry.getKey() + ": " + entry.getValue());
			}
			
			System.out.println("Contagem Total de SS: " + builderSS.size());
			
			try{
				
				Workbook workbook = new XSSFWorkbook();
				Sheet sheet = workbook.createSheet("Contagem Whatsapp");
				
				Row header = sheet.createRow(0);
				header.createCell(0).setCellValue("Motivo");
				header.createCell(1).setCellValue("Quantidade");
				
				int linhaExcel = 1;
				
				for (Map.Entry<String, Integer> entry : contagem.entrySet()) {
					
					
					
					String chave = entry.getKey();
					Integer valor = entry.getValue();
					
					Row novaLinha = sheet.createRow(linhaExcel);
					novaLinha.createCell(0).setCellValue(chave);
					novaLinha.createCell(1).setCellValue(valor);
							
					linhaExcel++;
				}
				
				try(FileOutputStream fileOutputStream = new FileOutputStream("C:/Users/E21057649/Downloads/contagemWhatsapp.xlsx")){
					
					workbook.write(fileOutputStream);
					System.out.println("Arquivo excel criado");
					
				}catch(Exception e) {
					
					System.err.println(e);
				}
				
			}catch(Exception e) {
				
				System.err.println("Não foi possivel salvar o arquivo excel");
			}
			
		}catch(Exception e) {
			
		}
	}
}
