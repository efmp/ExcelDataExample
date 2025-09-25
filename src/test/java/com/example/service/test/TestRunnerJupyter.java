package com.example.service.test;

import com.example.lib.otraversion.ExcelDatav1;
import com.example.lib.otraversion.ExcelDatav2;
import org.junit.jupiter.api.DisplayName;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.Arguments;
import org.junit.jupiter.params.provider.MethodSource;

import java.util.LinkedList;
import java.util.List;
import java.util.stream.Stream;

public class TestRunnerJupyter {

    private static Stream<Arguments> Data(){
        ExcelDatav2 ed = new ExcelDatav2();
        ed.excelPath("Folder","NombreExcel");
        ed.getExecutionsTests();
        Object[][] objeto = ed.getData();

        List<Arguments> arguments = new LinkedList<>();
        for (Object[] objects : objeto) {
            arguments.add(Arguments.of(objects[0], objects[1]));
        }
        return arguments.stream();
    }

    @ParameterizedTest
    @MethodSource(value = "Data")
    @DisplayName(value = "Executions")
    public void executionTest(String hoja, String caseId) throws Exception{
        ExcelDatav2.FUNCION_ACTUAL = hoja;
        ExcelDatav2.ID_ACTUAL = caseId;
            //TuOperacion
    }

}

