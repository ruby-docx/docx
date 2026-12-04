require 'docx/containers/table_row'
require 'docx/containers/table_column'
require 'docx/containers/container'

module Docx
  module Elements
    module Containers
      class Table
        include Container
        include Elements::Element

        def self.tag
          'tbl'
        end

        def initialize(node, document_properties = {}, doc = nil)
          @node = node
          @properties_tag = 'tblGrid'
          @document_properties = document_properties
          @document = doc
        end

        # Array of row
        def rows
          @node.xpath('w:tr').map {|r_node| Containers::TableRow.new(r_node, @document_properties, @document) }
        end

        def row_count
          @node.xpath('w:tr').count
        end

        # Array of column
        def columns
          column_cells = Array.new(column_count) { [] }
          @node.xpath('w:tr').each do |row|
            # The row's own cells, not those of a table nested in one; a merged
            # cell (w:gridSpan) belongs to every grid column it covers.
            grid_index = 0
            row.xpath('w:tc | w:sdt/w:sdtContent/w:tc').each do |cell|
              span = cell.at_xpath('w:tcPr/w:gridSpan/@w:val').to_s.to_i
              span = 1 if span < 1
              span.times do
                column_cells[grid_index] << cell if grid_index < column_count
                grid_index += 1
              end
            end
          end
          column_cells.map { |cells| Containers::TableColumn.new(cells, @document_properties, @document) }
        end

        def column_count
          @node.xpath('w:tblGrid/w:gridCol').count
        end

        # Iterate over each row within a table
        def each_rows
          rows.each { |r| yield(r) }
        end
        
      end
    end
  end
end
