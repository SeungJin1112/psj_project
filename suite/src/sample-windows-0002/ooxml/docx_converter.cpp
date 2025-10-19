#include "docx_converter.h"

namespace ooxml
{
    DocxConverter::DocxConverter(const std::set<std::string> &extractedFiles) : m_extractedFiles(extractedFiles) {}

    bool DocxConverter::ConvertToPdf(const std::string &outputPath)
    {
        if (m_extractedFiles.find("word/document.xml") == m_extractedFiles.end())
            return false;

        std::vector<std::vector<DOCX_ELEMENT>> docxElements = ParseDocument();

        if (docxElements.empty())
            return false;

        return ConvertToPdfInternal(outputPath, docxElements);
    }

    std::vector<std::vector<DOCX_ELEMENT>> DocxConverter::ParseDocument()
    {
        std::vector<std::vector<DOCX_ELEMENT>> docxElements;
        tinyxml2::XMLDocument doc;

        if (doc.LoadFile("word/document.xml") != tinyxml2::XML_SUCCESS)
            return docxElements;

        tinyxml2::XMLElement *body = doc.RootElement()->FirstChildElement("w:body");

        if (body == nullptr)
            return docxElements;

        ParseDocumentInternal(body, docxElements);

        return docxElements;
    }

    void DocxConverter::ParseDocumentInternal(
        tinyxml2::XMLElement* element,
        std::vector<std::vector<DOCX_ELEMENT>>& docxElements,
        const std::string &parentName)
    {
        if (element == nullptr)
            return;

        const char *raw = element->Name();
        std::string name = raw ? raw : "";

        DOCX_ELEMENT e = {};

        if (name.compare("w:p") == 0x00)
        {
            e.type = DOCX_ELEMENT::TYPE::PARAGRAPH_BREAK;
            docxElements.back().push_back(e);
        }
        else if (name.compare("w:tbl") == 0x00)
        {
            e.type = DOCX_ELEMENT::TYPE::TABLE;
            docxElements.back().push_back(e);
        }
        else if (name.compare("w:sectPr") == 0x00)
        {
            if (ParseSectionPropertiesElement(element, e))
                docxElements.back().push_back(e);

            return;
        }
        else if (parentName.compare("w:r") == 0x00 && name.compare("w:rPr") == 0x00)
        {
            return;
        }
        else if (parentName.compare("w:r") == 0x00 && name.compare("w:t") == 0x00)
        {
            raw = element->GetText();
            std::string text = raw ? raw : "";

            e.type = DOCX_ELEMENT::TYPE::TEXT;
            e.data.insert(e.data.end(), text.begin(), text.end());
            docxElements.back().push_back(e);
        }
        else if (parentName.compare("w:pPr") == 0x00 && name.compare("w:jc") == 0x00)
        {
            // center, left, right, both
            raw = element->Attribute("w:val");
            std::string wVal = raw ? raw : "";

            e.type = DOCX_ELEMENT::TYPE::JUSTIFICATION;
            e.data.insert(e.data.end(), wVal.begin(), wVal.end());
            docxElements.back().push_back(e);
        }
        else if (parentName.compare("w:pPr") == 0x00 && name.compare("w:pStyle") == 0x00)
        {

        }
        else if (parentName.compare("w:pPr") == 0x00 && name.compare("w:rPr") == 0x00)
        {

        }
        else if (parentName.compare("w:drawing") == 0x00 && name.compare("wp:inline") == 0x00)
        {
            if (ParseDrawingElement(element, e))
                docxElements.back().push_back(e);

            return;
        }

        for (tinyxml2::XMLElement* child = element->FirstChildElement(); child; child = child->NextSiblingElement())
        {
            if (parentName.empty())
            {
                std::vector<DOCX_ELEMENT> elements;
                docxElements.push_back(elements);
            }

            ParseDocumentInternal(child, docxElements, name);
        }
    }

    bool DocxConverter::ParseSectionPropertiesElement(tinyxml2::XMLElement* element, DOCX_ELEMENT &e)
    {
        e.type = DOCX_ELEMENT::TYPE::SECTION_BREAK;

        double width = 0.0;
        double height = 0.0;
        double marginTop = 0.0;
        double marginBottom = 0.0;
        double marginLeft = 0.0;
        double marginRight = 0.0;

        tinyxml2::XMLElement* pgSz = element->FirstChildElement("w:pgSz");

        if (pgSz != nullptr)
        {
            const char* w = pgSz->Attribute("w:w");
            const char* h = pgSz->Attribute("w:h");
            width = w ? (std::stod(w) / 20.0) : 0.0;
            height = h ? (std::stod(h) / 20.0) : 0.0;
        }

        tinyxml2::XMLElement* pgMar = element->FirstChildElement("w:pgMar");

        if (pgMar != nullptr)
        {
            const char* top = pgMar->Attribute("w:top");
            const char* bottom = pgMar->Attribute("w:bottom");
            const char* left = pgMar->Attribute("w:left");
            const char* right = pgMar->Attribute("w:right");
            marginTop = top ? (std::stod(top) / 20.0) : 0.0;
            marginBottom = bottom ? (std::stod(bottom) / 20.0) : 0.0;
            marginLeft = left ? (std::stod(left) / 20.0) : 0.0;
            marginRight = right ? (std::stod(right) / 20.0) : 0.0;
        }

        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&width), reinterpret_cast<unsigned char*>(&width) + sizeof(width));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&height), reinterpret_cast<unsigned char*>(&height) + sizeof(height));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&marginTop), reinterpret_cast<unsigned char*>(&marginTop) + sizeof(marginTop));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&marginBottom), reinterpret_cast<unsigned char*>(&marginBottom) + sizeof(marginBottom));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&marginLeft), reinterpret_cast<unsigned char*>(&marginLeft) + sizeof(marginLeft));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&marginRight), reinterpret_cast<unsigned char*>(&marginRight) + sizeof(marginRight));

        return true;
    }

    bool DocxConverter::ParseDrawingElement(tinyxml2::XMLElement* element, DOCX_ELEMENT &e)
    {
        e.type = DOCX_ELEMENT::TYPE::IMAGE;

        // width        [size: 0x08(double)] len=8,id=7
        // height       [size: 0x08(double)] len=16,id=15
        // x position   [size: 0x08(double)] len=24,id=23
        // y position   [size: 0x08(double)] len=32,id=31
        // rotation     [size: 0x08(double)] len=40,id=39
        // border width [size: 0x08(double)] len=48,id=47
        // border color [size: 260(unsigned char)] len=308,id=307
        // image path   [size: 260(unsigned char)] len=568,id=567
        double width = 0.0;
        double height = 0.0;
        double posX = 0.0;
        double posY = 0.0;
        double rotation = 0.0;
        double borderWidth = 0.0;
        unsigned char borderColor[260] = {};
        unsigned char imagePath[260] = {};

        tinyxml2::XMLElement* extent = element->FirstChildElement("wp:extent");

        if (extent != nullptr)
        {
            const char* cx = extent->Attribute("cx");
            const char* cy = extent->Attribute("cy");
            width = cx ? (std::stod(cx) / 914400.0 * 72.0) : 0.0;
            height = cy ? (std::stod(cy) / 914400.0 * 72.0) : 0.0;
        }

        tinyxml2::XMLElement* graphic = element->FirstChildElement("a:graphic");
        tinyxml2::XMLElement* graphicData = graphic ? graphic->FirstChildElement("a:graphicData") : nullptr;
        tinyxml2::XMLElement* pic = graphicData ? graphicData->FirstChildElement("pic:pic") : nullptr;
        tinyxml2::XMLElement* spPr = pic ? pic->FirstChildElement("pic:spPr") : nullptr;
        tinyxml2::XMLElement* xfrm = spPr ? spPr->FirstChildElement("a:xfrm") : nullptr;

        if (xfrm != nullptr)
        {
            tinyxml2::XMLElement* off = xfrm->FirstChildElement("a:off");
            if (off != nullptr)
            {
                const char* x = off->Attribute("x");
                const char* y = off->Attribute("y");
                posX = x ? (std::stod(x) / 914400.0 * 72.0) : 0.0;
                posY = y ? (std::stod(y) / 914400.0 * 72.0) : 0.0;
            }

            const char* rot = xfrm->Attribute("rot");
            rotation = rot ? (std::stod(rot) / 60000.0) : 0.0;
        }

        tinyxml2::XMLElement* ln = spPr ? spPr->FirstChildElement("a:ln") : nullptr;

        if (ln != nullptr)
        {
            const char* w = ln->Attribute("w");
            borderWidth = w ? (std::stod(w) / 12700.0) : 0.0;
        }

        tinyxml2::XMLElement* solidFill = ln ? ln->FirstChildElement("a:solidFill") : nullptr;
        tinyxml2::XMLElement* srgbClr = solidFill ? solidFill->FirstChildElement("a:srgbClr") : nullptr;

        if (srgbClr != nullptr)
        {
            const char* val = srgbClr->Attribute("val");
            memcpy(borderColor, val, std::min(sizeof(borderColor) - 0x01, strlen(val)));
        }

        tinyxml2::XMLElement* blipFill = pic ? pic->FirstChildElement("pic:blipFill") : nullptr;
        tinyxml2::XMLElement* blip = blipFill ? blipFill->FirstChildElement("a:blip") : nullptr;

        if (blip == nullptr)
            return false;

        const char* embed = blip->Attribute("r:embed");

        if (embed == nullptr)
            return false;

        tinyxml2::XMLDocument rels;

        if (m_extractedFiles.find("word/_rels/document.xml.rels") == m_extractedFiles.end())
            return false;

        if (rels.LoadFile("word/_rels/document.xml.rels") != tinyxml2::XML_SUCCESS)
            return false;

        for (tinyxml2::XMLElement* relationship = rels.RootElement()->FirstChildElement("Relationship"); relationship; relationship = relationship->NextSiblingElement("Relationship"))
        {
            const char* id = relationship->Attribute("Id");
            const char* target = relationship->Attribute("Target");

            if (id == nullptr || target == nullptr || std::string(id).compare(embed) != 0x00)
                continue;

            std::string path = "word/" + std::string(target);

            if (m_extractedFiles.find(path) == m_extractedFiles.end())
                return false;

            memcpy(imagePath, path.c_str(), std::min(sizeof(imagePath) - 0x01, path.length()));
            break;
        }

        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&width), reinterpret_cast<unsigned char*>(&width) + sizeof(width));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&height), reinterpret_cast<unsigned char*>(&height) + sizeof(height));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&posX), reinterpret_cast<unsigned char*>(&posX) + sizeof(posX));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&posY), reinterpret_cast<unsigned char*>(&posY) + sizeof(posY));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&rotation), reinterpret_cast<unsigned char*>(&rotation) + sizeof(rotation));
        e.data.insert(e.data.end(), reinterpret_cast<unsigned char*>(&borderWidth), reinterpret_cast<unsigned char*>(&borderWidth) + sizeof(borderWidth));
        e.data.insert(e.data.end(), borderColor, borderColor + sizeof(borderColor));
        e.data.insert(e.data.end(), imagePath, imagePath + sizeof(imagePath));

        return true;
    }

    bool DocxConverter::ConvertToPdfInternal(
        const std::string &outputPath,
        const std::vector<std::vector<DOCX_ELEMENT>> &docxElements)
    {
        HPDF_Doc pdf = HPDF_New(nullptr, nullptr);

        if (pdf == nullptr)
            return false;

        HPDF_Page page = HPDF_AddPage(pdf);
        double pageWidth = 595.0;
        double pageHeight = 842.0;
        double marginTop = 72.0;
        double marginBottom = 72.0;
        double marginLeft = 72.0;
        double marginRight = 72.0;
        HPDF_REAL currentX = (HPDF_REAL)marginLeft;
        HPDF_REAL currentY = (HPDF_REAL)(pageHeight - marginTop);

        for (std::vector<std::vector<DOCX_ELEMENT>>::const_iterator elements = docxElements.begin(); elements != docxElements.end(); elements++)
        {
            for (std::vector<DOCX_ELEMENT>::const_iterator element = elements->begin(); element != elements->end(); element++)
            {
                switch (element->type)
                {
                case DOCX_ELEMENT::TYPE::SECTION_BREAK:
                {
                    pageWidth = *reinterpret_cast<const double*>(&element->data[0x00]);
                    pageHeight = *reinterpret_cast<const double*>(&element->data[0x08]);
                    marginTop = *reinterpret_cast<const double*>(&element->data[0x10]);
                    marginBottom = *reinterpret_cast<const double*>(&element->data[0x18]);
                    marginLeft = *reinterpret_cast<const double*>(&element->data[0x20]);
                    marginRight = *reinterpret_cast<const double*>(&element->data[0x28]);
                    currentX = (HPDF_REAL)marginLeft;
                    currentY = (HPDF_REAL)(pageHeight - marginTop);

                    HPDF_Page_SetWidth(page, (HPDF_REAL)pageWidth);
                    HPDF_Page_SetHeight(page, (HPDF_REAL)pageHeight);
                    break;
                }
                }
            }
        }

        for (std::vector<std::vector<DOCX_ELEMENT>>::const_iterator elements = docxElements.begin(); elements != docxElements.end(); elements++)
        {
            std::string justification = "left";

            for (std::vector<DOCX_ELEMENT>::const_iterator element = elements->begin(); element != elements->end(); element++)
            {
                switch (element->type)
                {
                case DOCX_ELEMENT::TYPE::PARAGRAPH_BREAK:
                {
                    currentX = (HPDF_REAL)marginLeft;
                    currentY -= (HPDF_REAL)14.0;

                    if (currentY < (HPDF_REAL)marginBottom)
                    {
                        page = HPDF_AddPage(pdf);
                        HPDF_Page_SetWidth(page, (HPDF_REAL)pageWidth);
                        HPDF_Page_SetHeight(page, (HPDF_REAL)pageHeight);
                        currentY = (HPDF_REAL)(pageHeight - marginTop);
                    }
                    break;
                }
                case DOCX_ELEMENT::TYPE::JUSTIFICATION:
                {
                    if (element->data.empty() == false)
                        justification.assign(reinterpret_cast<const char*>(element->data.data()), element->data.size());

                    break;
                }
                case DOCX_ELEMENT::TYPE::IMAGE:
                {
                    // width        [size: 0x08(double)] len=8,id=7
                    // height       [size: 0x08(double)] len=16,id=15
                    // x position   [size: 0x08(double)] len=24,id=23
                    // y position   [size: 0x08(double)] len=32,id=31
                    // rotation     [size: 0x08(double)] len=40,id=39
                    // border width [size: 0x08(double)] len=48,id=47
                    // border color [size: 260(unsigned char)] len=308,id=307
                    // image path   [size: 260(unsigned char)] len=568,id=567
                    double width = *reinterpret_cast<const double*>(&element->data[0x00]);
                    double height = *reinterpret_cast<const double*>(&element->data[0x08]);
                    double posX = *reinterpret_cast<const double*>(&element->data[0x10]);
                    double posY = *reinterpret_cast<const double*>(&element->data[0x18]);
                    double rotation = *reinterpret_cast<const double*>(&element->data[0x20]);
                    double borderWidth = *reinterpret_cast<const double*>(&element->data[0x28]);
                    const unsigned char* borderColor = &element->data[0x30];
                    const unsigned char* path = &element->data[0x134];

                    std::string imagePath(reinterpret_cast<const char*>(path), strnlen(reinterpret_cast<const char*>(path), 260));
                    std::string ext = std::filesystem::path(imagePath).extension().string();

                    HPDF_Image image = nullptr;

                    if (ext == ".jpg" || ext == ".jpeg")
                        image = HPDF_LoadJpegImageFromFile(pdf, imagePath.c_str());
                    else if (ext == ".png")
                        image = HPDF_LoadPngImageFromFile(pdf, imagePath.c_str());
                    else
                        break;

                    if (image == nullptr)
                        break;

                    double rad = rotation * M_PI / 180.0;
                    // double renderX = marginLeft + posX;
                    // double renderY = pageHeight - marginTop - posY - height;
                    double renderX = marginLeft;
                    double renderY = currentY - height;

                    if (justification == "center")
                        renderX = (pageWidth - width) / 2.0;
                    else if (justification == "right")
                        renderX = pageWidth - marginRight - width;

                    HPDF_Page_GSave(page);
                    HPDF_Page_Concat(page, (HPDF_REAL)cos(rad), (HPDF_REAL)sin(rad), (HPDF_REAL)-sin(rad), (HPDF_REAL)cos(rad), (HPDF_REAL)renderX, (HPDF_REAL)renderY);
                    HPDF_Page_DrawImage(page, image, 0x00, 0x00, (HPDF_REAL)width, (HPDF_REAL)height);

                    if (borderWidth > 0.0)
                    {
                        HPDF_Page_SetLineWidth(page, (HPDF_REAL)borderWidth);
                        HPDF_Page_Rectangle(page, 0x00, 0x00, (HPDF_REAL)width, (HPDF_REAL)height);

                        if (strlen(reinterpret_cast<const char*>(borderColor)) >= 0x06)
                        {
                            unsigned int r = 0x00;
                            unsigned int g = 0x00;
                            unsigned int b = 0x00;

                            sscanf(reinterpret_cast<const char*>(borderColor), "%02x%02x%02x", &r, &g, &b);
                            HPDF_Page_SetRGBStroke(page, (HPDF_REAL)(r / 255.0), (HPDF_REAL)(g / 255.0), (HPDF_REAL)(b / 255.0));
                        }

                        HPDF_Page_Stroke(page);
                    }

                    HPDF_Page_GRestore(page);
                    break;
                }
                }
            }
        }

        HPDF_SaveToFile(pdf, outputPath.c_str());
        HPDF_Free(pdf);
        return true;
    }
}