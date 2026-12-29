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

public class HandlerSheet {
	
	public static void fillIn(Workbook workbook, Object value) throws IllegalAccessException {
		Class<?> type = value.getClass();
		JXLSheet jxlSheel = type.getAnnotation(JXLSheet.class);
		Sheet sheet = workbook.getSheet(jxlSheel.name());
		if(sheet == null) {
			sheet = workbook.createSheet(jxlSheel.name());
		}
		fillIn(sheet, value);
	}
		
	public static void fillIn(Sheet sheet, Object value) throws IllegalAccessException {
		Class<?> type = value.getClass();
		for(Field field : type.getDeclaredFields()) {
			JXLCell jxlCell = field.getAnnotation(JXLCell.class);
			if(jxlCell != null) {
				field.setAccessible(true);
				Object val = field.get(value);
				addCellValue(sheet, val, jxlCell.row(), jxlCell.column());
				continue;
			}
			JXLRange jxlRange = field.getAnnotation(JXLRange.class);
			if(jxlRange != null) {
				field.setAccessible(true);
				addRandeValues(sheet, field.get(value), jxlRange);
			}
		}
	}
	
	private static void addRandeValues(Sheet sheet, Object value, JXLRange jxlRange) {
		Collection<Object> rande = new ArrayList<>();
		if(value.getClass().isArray()) {
			int l = Array.getLength(value);
			for(int i = 0; i < l; i++) {
				rande.add(Array.get(value, i));
			}
		}else if(value instanceof Collection collection) {
			rande.addAll(collection);
		}else {
			throw new ClassCastException("Failed to convert type ta rande");
		}
		switch(jxlRange.direction()) {
		case ROW:
			randeRow(sheet, rande, jxlRange.row(), jxlRange.column());
			break;
		case COLUMEN:
			randeColumen(sheet, rande, jxlRange.row(), jxlRange.column());
			break;
		}
	}
	
	private static void randeRow(Sheet sheet, Collection<? extends Object> rande, int row, int columen) {
		int i = columen;
		for(Object v : rande) {
			addCellValue(sheet, v, row, i);
			i++;
		}
	}
	
	private static void randeColumen(Sheet sheet, Collection<? extends  Object> rande, int row, int columen) {
		int i = row;
		for(Object v : rande) {
			addCellValue(sheet, v, i, columen);
			i++;
		}
	}
	
	private static void addCellValue(Sheet sheet, Object value, int rowPosition, int columenPosition) {
		Row row = getRow(sheet, rowPosition);
		Cell cell = getCell(row, columenPosition);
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
			throw new ClassCastException("The data type is not supported by Excel");
		}
	}
	
	private static Row getRow(Sheet sheet, int index) {
		Row row = sheet.getRow(index);
		return row == null ? sheet.createRow(index) : row;
	}
	
	private static Cell getCell(Row row, int index) {
		Cell cell = row.getCell(index);
		return  cell == null ? row.createCell(index) : cell;
	}

}
