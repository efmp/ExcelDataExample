package com.example.service.test;

import com.example.lib.Excel;
import org.testng.ITest;
import org.testng.annotations.BeforeMethod;
import org.testng.annotations.DataProvider;
import org.testng.annotations.Test;

public class Login implements ITest {
    private ThreadLocal<String> testName = new ThreadLocal<>();

    @DataProvider(name = "data")
    public Object[][] getDataUsers(){
        Excel ex = new Excel();
        ex.readExcel(getClass().getSimpleName());
        return ex.getData();
    }
    @Test(dataProvider = "data")
    public void testExcel(String[] args)
    {
        System.out.println("Testcase: "+args[0]);
        System.out.println("card:"+args[2]);
        System.out.println("doc:"+args[3]);
        System.out.println("pass:"+args[4]);
    }

    @BeforeMethod
    public void BeforeMethod(Object[] testData){
        testName.remove();
        testName.set("Login-");
    }
    @Override
    public String getTestName() {
        return testName.get();
    }
}
