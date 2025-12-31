const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        AlignmentType, WidthType, BorderStyle, ShadingType, HeadingLevel, LevelFormat } = require('docx');

const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 24 } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal",
        run: { size: 56, bold: true, color: "000000", font: "Arial" },
        paragraph: { spacing: { before: 240, after: 120 }, alignment: AlignmentType.CENTER } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, color: "000000", font: "Arial" },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, color: "000000", font: "Arial" },
        paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 1 } }
    ]
  },
  numbering: {
    config: [
      { reference: "bullet-list",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "req-list",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
    ]
  },
  sections: [{
    properties: {
      page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } }
    },
    children: [
      new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("Business Requirements Document")] }),
      new Paragraph({ children: [new TextRun("Product Description Page (PDP) Project")] }),
      new Paragraph({ spacing: { before: 240 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("1. Executive Summary")] }),
      new Paragraph({ children: [new TextRun("This document outlines the business requirements for developing a responsive Product Description Page (PDP) web application using Django framework with Bootstrap for the frontend and Docker for containerization.")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("2. Project Overview")] }),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.1 Purpose")] }),
      new Paragraph({ children: [new TextRun("To create a modern, responsive e-commerce product page that provides customers with comprehensive product information, images, and technical specifications in an intuitive and visually appealing interface.")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.2 Scope")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Single product display page with carousel")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Responsive design for mobile, tablet, and desktop")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Bootstrap-based UI components")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Django backend with Docker deployment")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("3. Functional Requirements")] }),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.1 Navigation Bar")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Display brand logo/name")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Include navigation menu items")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Responsive hamburger menu for mobile devices")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.2 Product Image Carousel")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Display multiple product images in carousel format")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Support navigation between images (previous/next controls)")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Include carousel indicators for image count")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Auto-play with pause on hover")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.3 Product Details Section")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Display product name as prominent heading")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Show product tagline/subtitle")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Display current price")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("List key product features with bullet points")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.4 Accordion Component")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Implement expandable/collapsible accordion")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Include Product Description section")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Include Technical Specifications section")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Only one section expanded at a time")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.5 Footer")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Display social media icons")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Include clickable social media links")] }),
      new Paragraph({ numbering: { reference: "req-list", level: 0 }, children: [new TextRun("Copyright information")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("4. Technical Requirements")] }),
      
      new Table({
        columnWidths: [3120, 6240],
        margins: { top: 100, bottom: 100, left: 180, right: 180 },
        rows: [
          new TableRow({
            tableHeader: true,
            children: [
              new TableCell({
                borders: cellBorders,
                width: { size: 3120, type: WidthType.DXA },
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                children: [new Paragraph({ alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Component", bold: true })] })]
              }),
              new TableCell({
                borders: cellBorders,
                width: { size: 6240, type: WidthType.DXA },
                shading: { fill: "D5E8F0", type: ShadingType.CLEAR },
                children: [new Paragraph({ alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Technology", bold: true })] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({ borders: cellBorders, width: { size: 3120, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Backend Framework")] })] }),
              new TableCell({ borders: cellBorders, width: { size: 6240, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Django 4.x")] })] })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({ borders: cellBorders, width: { size: 3120, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Frontend Framework")] })] }),
              new TableCell({ borders: cellBorders, width: { size: 6240, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Bootstrap 5.x")] })] })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({ borders: cellBorders, width: { size: 3120, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Database")] })] }),
              new TableCell({ borders: cellBorders, width: { size: 6240, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("PostgreSQL")] })] })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({ borders: cellBorders, width: { size: 3120, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Containerization")] })] }),
              new TableCell({ borders: cellBorders, width: { size: 6240, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Docker & Docker Compose")] })] })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({ borders: cellBorders, width: { size: 3120, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Web Server")] })] }),
              new TableCell({ borders: cellBorders, width: { size: 6240, type: WidthType.DXA },
                children: [new Paragraph({ children: [new TextRun("Gunicorn with Nginx")] })] })
            ]
          })
        ]
      }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("5. Non-Functional Requirements")] }),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.1 Performance")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Page load time under 3 seconds")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Optimized images for web delivery")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Lazy loading for carousel images")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.2 Responsiveness")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Mobile-first responsive design")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Support for screen sizes from 320px to 1920px")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Touch-friendly controls for mobile devices")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.3 Browser Compatibility")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Chrome (latest 2 versions)")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Firefox (latest 2 versions)")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Safari (latest 2 versions)")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Edge (latest 2 versions)")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("5.4 Accessibility")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("WCAG 2.1 Level AA compliance")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Keyboard navigation support")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Screen reader compatibility")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Alt text for all images")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("6. Data Model Requirements")] }),
      new Paragraph({ children: [new TextRun("The application requires the following data entities:")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.1 Product")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Product name")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Tagline/subtitle")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Price")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Description (rich text)")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Created and updated timestamps")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.2 Product Images")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Image file")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Alt text")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Display order")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Relationship to Product")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.3 Product Features")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Feature text")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Display order")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Relationship to Product")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.4 Technical Specifications")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Specification name")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Specification value")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Display order")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Relationship to Product")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("7. Deployment Requirements")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Docker container for Django application")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Docker container for PostgreSQL database")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Docker Compose for orchestration")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Environment-based configuration")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Volume mounting for static files and media")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("8. Success Criteria")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Fully responsive page working on all target devices")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("All functional components operating correctly")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Application successfully containerized with Docker")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Database properly integrated and functional")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Page load performance meets requirements")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Browser compatibility verified")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("9. Assumptions and Constraints")] }),
      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.1 Assumptions")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Product content will be managed through Django admin interface")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Images will be provided in web-optimized formats")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Docker environment is available for deployment")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.2 Constraints")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Must use Bootstrap framework for UI components")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Must be containerized using Docker")] }),
      new Paragraph({ numbering: { reference: "bullet-list", level: 0 }, children: [new TextRun("Single product display only")] }),
      new Paragraph({ spacing: { before: 120 }, children: [new TextRun("")] }),

      new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("10. Approval")] }),
      new Paragraph({ children: [new TextRun("This Business Requirements Document has been prepared for the Product Description Page project and requires stakeholder approval before development begins.")] })
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/PDP_BRD.docx", buffer);
  console.log("BRD document created successfully!");
});
