package dlkh.test.pdf.controller;


import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.docx4j.Docx4J;
import org.docx4j.XmlUtils;
import org.docx4j.convert.out.ConversionFeatures;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.fonts.BestMatchingMapper;
import org.docx4j.fonts.Mapper;
import org.docx4j.fonts.PhysicalFonts;
import org.docx4j.jaxb.Context;
import org.docx4j.openpackaging.exceptions.Docx4JException;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.springframework.core.io.Resource;
import org.springframework.core.io.support.PathMatchingResourcePatternResolver;
import org.springframework.util.ResourceUtils;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.RestController;

import java.awt.*;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.OutputStream;


@Slf4j
@RequiredArgsConstructor
@RestController
public class PrintingController {


    @GetMapping("/test")
    public void test() throws Docx4JException, FileNotFoundException {
        String path = System.getProperty("java.io.tmpdir") + "/test-output.pdf";
        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(ResourceUtils.getFile("classpath:templates/khmer-document.docx"));

        try (OutputStream os = new FileOutputStream(path)) {
            // Load custom fonts
            wordMLPackage.setFontMapper(loadFonts());


            // Inspect fonts
            FOSettings foSettings = new FOSettings(wordMLPackage);
            log.info("===> Now you can inspect generated font settings in case of any issues <==== ");
            log.info(XmlUtils.marshaltoString(foSettings.getFopConfig(), Context.getFopConfigContext()));


            // Delete older export if exist to avoid preview the outdated file
            new File(path).deleteOnExit();


            // Export to PDF, option 1
//            Docx4J.toPDF(wordMLPackage, os);


            // Export to PDF, option 2
            // to use Docx4J.toFO instead, uncomment:
            foSettings.setOpcPackage(wordMLPackage);
            foSettings.getFeatures().remove(ConversionFeatures.PP_COMMON_CONTAINERIZATION);
            System.out.println(foSettings.getFeatures());
            Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    private Mapper loadFonts() throws Exception {
//        PhysicalFonts.discoverPhysicalFonts();

        PathMatchingResourcePatternResolver resolver = new PathMatchingResourcePatternResolver();
        Resource[] resources = resolver.getResources("classpath:fonts/*");
        Mapper fontMapper = new BestMatchingMapper();  // Good for Linux (and OSX?)

        for (Resource resource : resources) {
            PhysicalFonts.addPhysicalFont(resource.getURI());

            Font font = Font.createFont(Font.TRUETYPE_FONT, resource.getInputStream());
            fontMapper.put(font.getFontName(), PhysicalFonts.get(font.getFontName()));
        }

        return fontMapper;
    }
}
