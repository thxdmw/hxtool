package com.thx.word;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import com.thx.word.config.XWPFRunConfig;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.HashMap;
import java.util.Map;

/**
 * @author tanghaixin
 * @date 2024年10月29日 10:58
 */
public class WordUtil extends AbstractWordUtil {

    /**
     * 创建{@link XWPFDocument}，如果文件已存在则读取之，否则创建新的
     *
     * @param templateFile docx文件
     * @return {@link XWPFDocument}
     */
    public static XWPFDocument readWordTemplate(InputStream templateFile) {
        try {
            if (templateFile != null){
                return new XWPFDocument(templateFile);
            }
            return new XWPFDocument();
        } catch (Exception e) {
            throw new RuntimeException("创建文档失败");
        }
    }


    /**
     * 填充模版
     *
     * @param document
     * @param params
     * @return
     * @throws IOException
     */
    public static ByteArrayOutputStream fillTemplate(XWPFDocument document, Map<String, XWPFRunConfig> params) {
        fillXWPFParagraph(document, params);
        fillXWPFTable(document, params);
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        try {
            document.write(out);
        } catch (IOException e) {
            throw new RuntimeException("填充模版失败");
        }
        return out;
    }

    /**
     * 构建填充参数
     *
     * @param map
     * @return
     */
    public static HashMap<String, XWPFRunConfig> buildParams(HashMap<String, Object> map) {
        HashMap<String, XWPFRunConfig> paramsMap = new HashMap<>();
        if (map.size() > 0) {
            for (String key : map.keySet()) {
                if (map.get(key) instanceof XWPFRunConfig) {
                    paramsMap.put(key, (XWPFRunConfig) map.get(key));
                } else {
                    XWPFRunConfig xwpfRunConfig = new XWPFRunConfig();
                    xwpfRunConfig.setText(map.get(key));
                    paramsMap.put(key, xwpfRunConfig);
                }
            }
        }
        return paramsMap;
    }
}
