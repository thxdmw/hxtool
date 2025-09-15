package com.thx.word;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import com.thx.word.config.XWPFRunConfig;

import java.io.*;
import java.nio.file.Files;
import java.nio.file.Paths;
import java.time.LocalDate;
import java.time.format.DateTimeFormatter;
import java.util.HashMap;

public class WordTest {

    @Test
    public void f1() throws IOException {
        System.out.println("开始");
        XWPFDocument doc = WordUtil.readWordTemplate(Files.newInputStream(Paths.get("src/test/resources/test.docx")));
        //参数
        HashMap<String, Object> map = new HashMap<>();
        map.put("title", new XWPFRunConfig().setText("标签").setColor("FF0000").setFontSize(100));
        map.put("content", "内容");
        map.put("name", "姓名");
        map.put("date", LocalDate.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd")));
        //构建参数
        HashMap<String, XWPFRunConfig> params = WordUtil.buildParams(map);

        //填充模版
        ByteArrayOutputStream out = WordUtil.fillTemplate(doc, params);
        //写入文件out.docx
        try (FileOutputStream fos = new FileOutputStream("out.docx")) {
            fos.write(out.toByteArray());
        } catch (IOException e) {
            throw new RuntimeException(e);
        }

    }
}
