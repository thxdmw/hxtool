package com.thx.word.config;

import java.util.List;

/**
 * @author tanghaixin
 * @date 2024年10月29日 10:56
 */

public class XWPFRunConfig implements XWPFRunDelimiter{

    //替换文本
    private Object text;

    private String[] placeholder = new String[]{"{{", "}}"};

    private String[] imagePlaceholder = new String[]{"{{@", "}}"};

    private List<ImageConfig> imageConfigList;

    //根据指定分隔符换行（分隔符 XWPFRunDelimiter.LINE_BREAK_DELIMITER）
    private Boolean isBreak = false;

    private Boolean originStyle = true;

    //颜色必须是 RGB 的 6 位十六进制字符串，不能带 #
    private String color;

    private Integer fontSize;


    public Object getText() {
        return this.text;
    }

    public XWPFRunConfig setText(Object text) {
        this.text = text;
        return this;
    }

    public String[] getPlaceholder() {
        return this.placeholder;
    }

    public XWPFRunConfig setPlaceholder(String[] placeholder) {
        this.placeholder = placeholder;
        return this;
    }

    public String[] getImagePlaceholder() {
        return this.imagePlaceholder;
    }

    public XWPFRunConfig setImagePlaceholder(String[] imagePlaceholder) {
        this.imagePlaceholder = imagePlaceholder;
        return this;
    }

    public List<ImageConfig> getImageConfigList() {
        return this.imageConfigList;
    }

    public XWPFRunConfig setImageConfigList(List<ImageConfig> imageConfigList) {
        this.imageConfigList = imageConfigList;
        return this;
    }

    public Boolean getIsBreak() {
        return this.isBreak;
    }

    public XWPFRunConfig setIsBreak(Boolean isBreak) {
        this.isBreak = isBreak;
        return this;
    }

    public Boolean getOriginStyle() {
        return this.originStyle;
    }

    public XWPFRunConfig setOriginStyle(Boolean originStyle) {
        this.originStyle = originStyle;
        return this;
    }

    public String getColor() {
        return this.color;
    }

    public XWPFRunConfig setColor(String color) {
        this.color = color;
        return this;
    }

    public Integer getFontSize() {
        return this.fontSize;
    }

    public XWPFRunConfig setFontSize(Integer fontSize) {
        this.fontSize = fontSize;
        return this;
    }
}
