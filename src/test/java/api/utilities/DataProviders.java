package api.utilities;

import java.io.IOException;
import org.testng.annotations.DataProvider;

public class DataProviders {

    // ✅ DataProvider to fetch all rows and columns
    @DataProvider(name = "Data")
    public String[][] getAllData() throws IOException {
        String path = System.getProperty("user.dir") + "//testData//Userdata.xlsx";

        ExcelUtils xl = new ExcelUtils(path);  // or XLUtility, depending on your class name

        int rownum = xl.getRowCount("Sheet1");
        int colcount = xl.getCellCount("Sheet1", 1);

        String apidata[][] = new String[rownum - 1][colcount]; // skip header

        for (int i = 1; i < rownum; i++) { // start from row 1
            for (int j = 0; j < colcount; j++) {
                apidata[i - 1][j] = xl.getCellData("Sheet1", i, j);
            }
        }
        return apidata;
    }

    @DataProvider(name = "UserNames")
    public String[] getUserNames() throws IOException {
        String path = System.getProperty("user.dir") + "//testData//Userdata.xlsx";
        ExcelUtils xl = new ExcelUtils(path);

        int rownum = xl.getRowCount("Sheet1");

        String usernames[] = new String[rownum - 1]; // skip header

        for (int i = 1; i < rownum; i++) { 
            usernames[i - 1] = xl.getCellData("Sheet1", i, 1); // column 1 = UserName
        }
        xl.close();
        return usernames;
    }

}
