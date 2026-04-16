module com.example.diplomagen {
    requires javafx.controls;
    requires javafx.fxml;
    requires javafx.web;
    requires kotlin.stdlib;

    requires org.controlsfx.controls;
    requires com.dlsc.formsfx;
    requires net.synedra.validatorfx;
    requires org.kordamp.ikonli.javafx;
    requires org.kordamp.bootstrapfx.core;
    requires eu.hansolo.tilesfx;
    requires org.apache.poi.ooxml;
    requires org.apache.commons.lang3;
    requires org.apache.commons.text;

    opens com.example.diplomagen to javafx.fxml;
    exports com.example.diplomagen;
}