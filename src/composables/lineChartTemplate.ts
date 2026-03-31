export const chartTemplate = `
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
     xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
     xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
     xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">

  <w:r>
    <w:drawing>
      <wp:inline>
        
        <!-- ✅ REQUIRED -->
        <wp:extent cx="5486400" cy="3200400"/>
        <wp:docPr id="1" name="Chart"/>
        <wp:cNvGraphicFramePr/>

        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">

            <c:chart>

              <!-- REQUIRED -->
              <c:autoTitleDeleted val="0"/>

              <!-- TITLE -->
              <c:title>
                <c:tx>
                  <c:rich>
                    <a:p>
                      <a:r>
                        <a:t>{{TITLE}}</a:t>
                      </a:r>
                    </a:p>
                  </c:rich>
                </c:tx>
              </c:title>

              <c:plotArea>
                <c:layout/>

                <c:lineChart>
                  <c:grouping val="standard"/>
                  <c:varyColors val="0"/>

                  {{SERIES_BLOCKS}}

                  <c:dLbls>
                    <c:showLegendKey val="0"/>
                    <c:showVal val="0"/>
                  </c:dLbls>

                  <c:axId val="524215352"/>
                  <c:axId val="524212472"/>
                </c:lineChart>

                <c:catAx>
                  <c:axId val="524215352"/>
                  <c:scaling>
                    <c:orientation val="minMax"/>
                  </c:scaling>
                  <c:axPos val="b"/>
                  <c:tickLblPos val="nextTo"/>
                  <c:crossAx val="524212472"/>
                </c:catAx>

                <c:valAx>
                  <c:axId val="524212472"/>
                  <c:scaling>
                    <c:orientation val="minMax"/>
                  </c:scaling>
                  <c:axPos val="l"/>
                  <c:crossAx val="524215352"/>
                </c:valAx>

              </c:plotArea>

              <c:legend>
                <c:legendPos val="b"/>
              </c:legend>

            </c:chart>

          </a:graphicData>
        </a:graphic>

      </wp:inline>
    </w:drawing>
  </w:r>
</w:p>
`