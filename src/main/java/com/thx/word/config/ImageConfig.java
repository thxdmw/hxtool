package com.thx.word.config;

import org.apache.poi.xwpf.usermodel.XWPFDocument;

import java.util.Random;

/**
 * @author tanghaixin
 * @date 2024年10月29日 15:33
 */
public class ImageConfig {

    private Object image = "";

    private String fileName = new Random().toString();

    private Integer imageType = XWPFDocument.PICTURE_TYPE_JPEG;

    private Integer height = 100;

    private Integer width = 100;

    public static int getPictureType(String imagePath) {
        if (imagePath.endsWith(".emf")) return XWPFDocument.PICTURE_TYPE_EMF;
        if (imagePath.endsWith(".wmf")) return XWPFDocument.PICTURE_TYPE_WMF;
        if (imagePath.endsWith(".pict")) return XWPFDocument.PICTURE_TYPE_PICT;
        if (imagePath.endsWith(".jpeg") || imagePath.endsWith(".jpg")) return XWPFDocument.PICTURE_TYPE_JPEG;
        if (imagePath.endsWith(".png")) return XWPFDocument.PICTURE_TYPE_PNG;
        if (imagePath.endsWith(".dib")) return XWPFDocument.PICTURE_TYPE_DIB;
        if (imagePath.endsWith(".gif")) return XWPFDocument.PICTURE_TYPE_GIF;
        if (imagePath.endsWith(".tiff")) return XWPFDocument.PICTURE_TYPE_TIFF;
        if (imagePath.endsWith(".eps")) return XWPFDocument.PICTURE_TYPE_EPS;
        if (imagePath.endsWith(".bmp")) return XWPFDocument.PICTURE_TYPE_BMP;
        if (imagePath.endsWith(".wpg")) return XWPFDocument.PICTURE_TYPE_WPG;
        return XWPFDocument.PICTURE_TYPE_PNG;
    }

    public Object getImage() {
        return this.image;
    }

    public void setImage(Object image) {
        this.image = image;
    }

    public String getFileName() {
        return this.fileName;
    }

    public void setFileName(String fileName) {
        this.fileName = fileName;
    }

    public Integer getImageType() {
        return this.imageType;
    }

    public void setImageType(Integer imageType) {
        this.imageType = imageType;
    }

    public Integer getHeight() {
        return this.height;
    }

    public void setHeight(Integer height) {
        this.height = height;
    }

    public Integer getWidth() {
        return this.width;
    }

    public void setWidth(Integer width) {
        this.width = width;
    }
}
