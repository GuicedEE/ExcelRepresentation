// SPDX-License-Identifier: Apache-2.0
module com.guicedee.excelrepresentation {
    exports com.guicedee.modules.services.excelrepresentation;

    requires com.guicedee.jsonrepresentation;
    requires org.apache.poi.ooxml;
    requires org.apache.poi.poi;
    requires org.json;
    requires tools.jackson.databind;
    requires static lombok;
    requires java.logging;
}
