Java + Excel

java version compile 17

# Examples

User class:

```
@JXLSheet(name = "Test")
public class User {
	
	@JXLCell(row = 1, column = 1)
	private String name;
	
	@JXLCell(row = 2, column = 1)
	private int age;
	
	@JXLCell(row = 3, column = 1)
	private boolean isMen;

	@JXLRange(row = 0, column = 0, direction = RandeDirection.ROW)
	private static final String[] ROWS = {"Type", "Value"};
	
	@JXLRange(row = 1, column = 0, direction = RandeDirection.COLUMEN)
	private static final String[] COLUMEN = {"Name", "Age", "isMen"};
	
	public User(String name, int age, boolean isMen) {
		this.name = name;
		this.age = age;
		this.isMen = isMen;
	}
	
}
```

code:

```
try(Workbook workbook = new XSSFWorkbook()){
	User user = new User("Tom", 12, true);
	HandlerShell.fillIn(workbook, user);
	try(OutputStream os = new FileOutputStream("Test.xlsx")){
		workbook.write(os);
	}
}
```

result:

|  | A | B | C |
| :--- | :--- | :--- | :--- |
| 1 | Type | Value |
| 2 | Name | Tom | 
| 3 | Age | 12
| 4 | isMen | true |
| 5 |

# Connect

maven:

```
<dependency>
	<groupId>ru.object-cat.jxl</groupId>
	<artifactId>jxl</artifactId>
	<version>0.1.0</version>
</dependency>
```

module java:

```
requires ru.objectcat.jxl;
```
