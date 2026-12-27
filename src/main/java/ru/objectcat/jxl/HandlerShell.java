package ru.objectcat.jxl;

import java.lang.reflect.Array;
import java.lang.reflect.Field;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.Calendar;
import java.util.Collection;
import java.util.Date;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.RichTextString;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;

import ru.objectcat.jxl.annotation.JXLCell;
import ru.objectcat.jxl.annotation.JXLSheet;
import ru.objectcat.jxl.annotation.JXLRange;

public class HandlerShell {
	
	public static void fillIn(Workbook workbook, Object value) throws IllegalAccessException {
		Class<?> type = value.getClass();
		JXLSheet jxlSheel = type.getAnnotation(JXLSheet.class);
		Sheet sheet = workbook.getSheet(jxlSheel.name());
		if(sheet == null) {
			sheet = workbook.createSheet(jxlSheel.name());
		}
		for(Field field : type.getDeclaredFields()) {
			JXLCell jxlCell = field.getAnnotation(JXLCell.class);
			if(jxlCell != null) {
				Row row = sheet.getRow(jxlCell.row());
				if(row == null) {
					row = sheet.createRow(jxlCell.row());
				}
				Cell cell = row.getCell(jxlCell.columen());
				if(cell == null) {
					cell = row.createCell(jxlCell.columen());	
				}
				field.setAccessible(true);
				Object val = field.get(value);
				addCell(cell, val);
				continue;
			}
			JXLRange jxlRange = field.getAnnotation(JXLRange.class);
			if(jxlRange != null) {
				field.setAccessible(true);
				Object val = field.get(value);
				Collection<Object> rande = new ArrayList<>();
				if(val.getClass().isArray()) {
					int l = Array.getLength(val);
					for(int i = 0; i < l; i++) {
						rande.add(Array.get(val, i));
					}
				}else if(val instanceof Collection col) {
					rande.addAll(col);
				}else {
					throw new ClassCastException("Failed to convert type to rande");
				}
				switch(jxlRange.direction()) {
				case ROW:
					randeRow(sheet, rande, jxlRange.row(), jxlRange.columen());
					break;
				case COLUMEN:
					randeColumen(sheet, rande, jxlRange.row(), jxlRange.columen());
					break;
				}
			}
		}
	}
	
	private static void randeRow(Sheet sheet, Collection<? extends Object> rande, int rowPosition, int columenPosition) {
		Row row = sheet.getRow(rowPosition);
		if(row == null) {
			row = sheet.createRow(rowPosition);
		}
		int i = columenPosition;
		for(Object v : rande) {
			Cell cell = row.getCell(i);
			if(cell == null) {
				cell = row.createCell(i);
			}
			addCell(cell, v);
			i++;
		}
	}
	
	private static void randeColumen(Sheet sheet, Collection<? extends  Object> rande, int rowPosition, int columenPosition) {
		int i = rowPosition;
		for(Object v : rande) {
			Row row = sheet.getRow(i);
			if(row == null) {
				row = sheet.createRow(i);
			}
			Cell cell = row.getCell(columenPosition);
			if(cell == null) {
				cell = row.createCell(columenPosition);
			}
			addCell(cell, v);
			i++;
		}
	}
	
	private static void addCell(Cell cell, Object value) {
		if(value instanceof String str) {
			cell.setCellValue(str);
		}else if(value instanceof Number number) {
			cell.setCellValue(number.doubleValue());
		}else if(value instanceof Date date) {
			cell.setCellValue(date);
		}else if(value instanceof Calendar calendar) {
			cell.setCellValue(calendar);
		}else if(value instanceof Boolean bool) {
			cell.setCellValue(bool);
		}else if(value instanceof LocalDate date) {
			cell.setCellValue(date);
		}else if(value instanceof LocalDateTime dateTime) {
			cell.setCellValue(dateTime);
		}else if(value instanceof RichTextString textString) {
			cell.setCellValue(textString);
		}else {
			throw new ClassCastException("The date type is not supported by Excel");
		}
	}

}
