package ru.objectcat.jxl;

import java.lang.reflect.Field;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.Calendar;
import java.util.Date;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.RichTextString;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import ru.objectcat.jxl.annotation.JCell;
import ru.objectcat.jxl.annotation.JSheet;

public class HandlerShell {
	
	public static void fillIn(Workbook workbook, Object value) throws IllegalAccessException {
		Class<?> type = value.getClass();
		JSheet jSheel = type.getAnnotation(JSheet.class);
		Sheet sheet = workbook.getSheet(jSheel.name());
		if(sheet == null) {
			sheet = workbook.createSheet(jSheel.name());
		}
		for(Field field : type.getDeclaredFields()) {
			JCell jCell = field.getAnnotation(JCell.class);
			if(jCell == null) {
				continue;
			}
			Row row = sheet.getRow(jCell.row());
			if(row == null) {
				row = sheet.createRow(jCell.row());
			}
			Cell cell = row.getCell(jCell.columen());
			if(cell == null) {
				cell = row.createCell(jCell.columen());
			}
			field.setAccessible(true);
			Object val = field.get(value);
			if(val instanceof String str) {
				cell.setCellValue(str);
			}else if(val instanceof Number number) {
				cell.setCellValue(number.doubleValue());
			}else if(val instanceof Date date) {
				cell.setCellValue(date);
			}else if(val instanceof Calendar calendar) {
				cell.setCellValue(calendar);
			}else if(val instanceof Boolean bool) {
				cell.setCellValue(bool);
			}else if(val instanceof LocalDate localDate) {
				cell.setCellValue(localDate);
			}else if(val instanceof LocalDateTime localDateTime) {
				cell.setCellValue(localDateTime);
			}else if(val instanceof RichTextString textString) {
				cell.setCellValue(textString);
			}else {
				throw new ClassCastException("The data type is not supported by Excel");
			}
		}
	}

}
