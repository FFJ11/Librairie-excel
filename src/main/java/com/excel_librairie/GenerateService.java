package com.excel_librairie;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.springframework.stereotype.Service;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.lang.reflect.Field;
import java.util.*;


@Service
public class GenerateService {



    public void generateExcelFromJson(String jsonContent, ByteArrayOutputStream outputStream, List<String> columnNames) throws IOException {
        ObjectMapper objectMapper = new ObjectMapper();
        JsonNode rootNode = objectMapper.readTree(jsonContent);

        List<Map<String, Object>> dataList = new ArrayList<>();

        // Handling both array and single object JSONs
        if (rootNode.isArray()) {
            for (JsonNode node : rootNode) {
                Map<String, Object> dataMap = extractDataFromJsonNode(node, columnNames);
                dataList.add(dataMap);
            }
        } else {
            Map<String, Object> dataMap = extractDataFromJsonNode(rootNode, columnNames);
            dataList.add(dataMap);
        }

        if (dataList.isEmpty()) {
            throw new IllegalArgumentException("Data list is empty or null");
        }

        Workbook workbook = new SXSSFWorkbook();
        Sheet sheet = workbook.createSheet("Sheet1");

        // Create header row
        Row headerRow = sheet.createRow(0);
        for (int i = 0; i < columnNames.size(); i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(columnNames.get(i));
        }

        // Create data rows
        for (int i = 0; i < dataList.size(); i++) {
            Row dataRow = sheet.createRow(i + 1);
            Map<String, Object> dataMap = dataList.get(i);
            for (int j = 0; j < columnNames.size(); j++) {
                Cell cell = dataRow.createCell(j);
                Object value = dataMap.get(columnNames.get(j));
                if (value != null) {
                    if (value instanceof Number) {
                        cell.setCellValue(((Number) value).doubleValue());
                    } else if (value instanceof Boolean) {
                        cell.setCellValue((Boolean) value);
                    } else {
                        cell.setCellValue(value.toString());
                    }
                }
            }
        }

        workbook.write(outputStream);
        workbook.close();
    }

    private Map<String, Object> extractDataFromJsonNode(JsonNode node, List<String> columnNames) {
        Map<String, Object> dataMap = new HashMap<>();
        for (String columnName : columnNames) {
            JsonNode valueNode = getNodeByPath(node, columnName);
            if (valueNode != null && !valueNode.isMissingNode()) {
                if (valueNode.isValueNode()) {
                    dataMap.put(columnName, valueNode.asText());
                } else {
                    dataMap.put(columnName, valueNode.toString());
                }
            }
        }
        return dataMap;
    }

    private JsonNode getNodeByPath(JsonNode node, String path) {
        String[] parts = path.split("\\.");
        JsonNode currentNode = node;
        for (String part : parts) {
            if (currentNode != null) {
                currentNode = currentNode.get(part);
            } else {
                return null;
            }
        }
        return currentNode;
    }
}
