package com.thx.word;

import org.apache.poi.util.IOUtils;
import org.apache.poi.util.Units;
import org.apache.poi.xwpf.usermodel.*;
import com.thx.word.config.ImageConfig;
import com.thx.word.config.XWPFRunConfig;
import com.thx.word.config.XWPFRunDelimiter;

import java.io.ByteArrayInputStream;
import java.io.File;
import java.io.InputStream;
import java.net.URL;
import java.util.List;
import java.util.Map;

/**
 * @author tanghaixin
 * @date 2024年10月31日 11:31
 */
public abstract class AbstractWordUtil {

    //处理段落
    static void fillXWPFParagraph(XWPFDocument document, Map<String, XWPFRunConfig> params) {
        // 处理段落中的占位符
        for (XWPFParagraph paragraph : document.getParagraphs()) {
            for (XWPFRun run : paragraph.getRuns()) {
                String text = run.getText(0);
                if (text != null) {
                    for (Map.Entry<String, XWPFRunConfig> entry : params.entrySet()) {
                        text = text.replace(entry.getKey(), entry.getValue().getText().toString());
                    }
                    run.setText(text, 0);
                }
            }
        }
    }

    //处理表格
    static void fillXWPFTable(XWPFDocument document, Map<String, XWPFRunConfig> params) {
        // 处理表格中的占位符
        for (XWPFTable table : document.getTables()) {
            for (XWPFTableRow row : table.getRows()) {
                for (XWPFTableCell cell : row.getTableCells()) {
                    fillXWPFTableCell(cell, params);
                }
            }
        }
    }

    //处理表格中的每个单元格
    private static void fillXWPFTableCell(XWPFTableCell cell, Map<String, XWPFRunConfig> params) {
        StringBuilder textBuilder = new StringBuilder();
        for (XWPFParagraph paragraph : cell.getParagraphs()) {
            //清空
            textBuilder.setLength(0);
            for (XWPFRun run : paragraph.getRuns()) {
                textBuilder.append(run.getText(0));
            }
            String paragraphText = textBuilder.toString();
            for (Map.Entry<String, XWPFRunConfig> entry : params.entrySet()) {
                XWPFRunConfig xwpfRunConfig = entry.getValue();
                String placeholder = xwpfRunConfig.getPlaceholder()[0] + entry.getKey() + xwpfRunConfig.getPlaceholder()[1];
                String imagePlaceholder = xwpfRunConfig.getImagePlaceholder()[0] + entry.getKey() + xwpfRunConfig.getImagePlaceholder()[1];
                //文本替换
                if (paragraphText.contains(placeholder)) {
                    paragraphText = paragraphText.replace(placeholder, xwpfRunConfig.getText().toString());
                    XWPFRun oldRun = getOriginRunAndClearContent(paragraph);
                    //设置原本的样式还是新样式
                    if (entry.getValue().getOriginStyle() && oldRun != null) {
                        //设置样式
                        setTextStyle(oldRun, entry.getValue());
                        //是否换行
                        if (xwpfRunConfig.getIsBreak()) {
                            setTextBreak(oldRun, paragraphText);
                        } else {
                            oldRun.setText(paragraphText, 0);
                        }
                    } else {
                        // 清空所有的runs，重新设置文本
                        clearRuns(paragraph);
                        XWPFRun newRun = paragraph.createRun();
                        //设置样式
                        setTextStyle(newRun, entry.getValue());
                        //是否换行
                        if (xwpfRunConfig.getIsBreak()) {
                            setTextBreak(newRun, paragraphText);
                        } else {
                            newRun.setText(paragraphText, 0);
                        }
                    }
                    //图片替换
                } else if (paragraphText.contains(imagePlaceholder)) {
                    paragraphText = paragraphText.replace(imagePlaceholder, ""); // 清空占位符
                    clearRuns(paragraph);
                    //根据指定图像大小填充
                    insertImages(paragraph, entry.getValue());
                }
            }
        }
    }

    private static void setTextBreak(XWPFRun oldRun, String paragraphText) {
        String[] split = paragraphText.split(XWPFRunDelimiter.LINE_BREAK_DELIMITER);
        for (int i = 0; i < split.length; i++) {
            oldRun.setText(split[i]);
            oldRun.addBreak();
        }
    }

    private static void insertImages(XWPFParagraph paragraph, XWPFRunConfig xwpfRunConfig) {
        List<ImageConfig> imageList = xwpfRunConfig.getImageConfigList();
        if (imageList != null && imageList.size() > 0) {
            //创建文本运行
            XWPFRun run = paragraph.createRun();
            for (ImageConfig imageConfig : imageList) {
                try {
                    InputStream inputStream = null;
                    int pictureType = imageConfig.getImageType();
                    if (imageConfig.getImage() instanceof URL) {
                        URL imageUrl = (URL) imageConfig.getImage();
                        inputStream = imageUrl.openStream();
                        pictureType = ImageConfig.getPictureType(imageUrl.getPath());
                    } else if (imageConfig.getImage() instanceof InputStream) {
                        inputStream = ((InputStream) imageConfig.getImage());
                    }
                    byte[] imageBytes = IOUtils.toByteArray(inputStream);
                    // 插入图片
                    run.addPicture(new ByteArrayInputStream(imageBytes), pictureType, imageConfig.getFileName(),
                            Units.toEMU(imageConfig.getWidth()), Units.toEMU(imageConfig.getHeight()));
                    paragraph.getCTP().addNewR().addNewDrawing();
                } catch (Exception e) {
                    throw new RuntimeException(e);
                }
            }
        }
    }

    //获取段落中的原始 XWPFRun 并清空内容
    private static XWPFRun getOriginRunAndClearContent(XWPFParagraph paragraph) {
        XWPFRun oldRun = null;
        for (XWPFRun run : paragraph.getRuns()) {
            run.setText("", 0);
            if (oldRun == null) {
                oldRun = run;
            }
        }
        return oldRun;
    }

    //删除段落中的所有 XWPFRun
    private static void clearRuns(XWPFParagraph paragraph) {
        int runsCount = paragraph.getRuns().size();
        for (int i = runsCount - 1; i >= 0; i--) {
            paragraph.removeRun(i);
        }
    }

    //设置 XWPFRun 文本样式
    private static void setTextStyle(XWPFRun xwpfRun, XWPFRunConfig xwpfRunConfig) {
        if (xwpfRunConfig.getColor() != null) {
            xwpfRun.setColor(xwpfRunConfig.getColor());
        }
        if (xwpfRunConfig.getFontSize() != null) {
            xwpfRun.setFontSize(xwpfRunConfig.getFontSize());
        }
    }

    public static boolean exist(File file) {
        return (null != file) && file.exists();
    }

}
