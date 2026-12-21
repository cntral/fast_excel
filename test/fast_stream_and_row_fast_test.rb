require_relative 'test_helper'
require 'zip'
require 'digest'
require 'tmpdir'
require 'bigdecimal'

class FastStreamAndRowFastTest < Minitest::Test
  CustomText = Struct.new(:text) do
    def to_s
      text
    end
  end

  def read_zip_parts(path)
    parts = {}
    Zip::File.open(path) do |zip|
      zip.each do |entry|
        parts[entry.name] = entry.get_input_stream { |stream| stream.read }
      end
    end
    parts
  end

  def test_append_row_fast_path_executes_and_matches_write_value_byte_for_byte
    Dir.mktmpdir do |dir|
      fast_path = File.join(dir, 'fast.xlsx')
      slow_path = File.join(dir, 'slow.xlsx')

      rows = [
        ['00123', 'Valve <A> & "B" \'C\' µg/m³ Straße ∞', nil, '', 0.0, -0.0, 42, 12.3456789012345, 'Note: check valve', 'https://cntral.me/accounts/1/facilities/2/emission_components/101'],
        ['00000', "Tab\there\nNewline\rCR", 'ok', 'plain', 1.0e-12, 1.0e+12, -99, (1.0 / 3.0), '10:30 AM', 'http://example.com/a?x=1&y=2'],
        ['042:99%', "Ctrl \x01\x02\x07\x08 end", nil, '007', 0.1 + 0.2, 62.749585358342806, 0, 0.001999310769603815, '50% off', 'https://cntral.me/test']
      ]
      headers = ['Tag #', 'Notes', 'Blank', 'Empty', 'Num1', 'Num2', 'Int', 'Float', 'ColonText', 'URL']

      # Fast path via append_row (constant_memory: true)
      wb_fast = FastExcel.open(fast_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_fast = wb_fast.add_worksheet('Sheet1')
      ws_fast.text_columns = [0]
      zero_fmt_f = wb_fast.number_format('General;-General;[Color16]0')
      ws_fast.set_column(4, 7, nil, zero_fmt_f)
      ws_fast.append_row(headers, wb_fast.bold_format)
      rows.each { |r| ws_fast.append_row(r) }
      assert_equal 4, ws_fast.fast_rows_written, 'Expected header + 3 eligible rows to use fast C path'
      assert_equal :no_error, wb_fast.close

      # Reference path via cell-by-cell write_value (constant_memory: true)
      wb_slow = FastExcel.open(slow_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_slow = wb_slow.add_worksheet('Sheet1')
      zero_fmt_s = wb_slow.number_format('General;-General;[Color16]0')
      ws_slow.set_column(4, 7, nil, zero_fmt_s)
      headers.each_with_index { |h, c| ws_slow.write_value(0, c, h, wb_slow.bold_format) }
      rows.each_with_index do |r, idx|
        r.each_with_index do |v, c|
          if c == 0 && v
            ws_slow.write_string(idx + 1, c, v.to_s, nil)
          else
            ws_slow.write_value(idx + 1, c, v, nil)
          end
        end
      end
      assert_equal 0, ws_slow.fast_rows_written
      assert_equal :no_error, wb_slow.close

      parts_fast = read_zip_parts(fast_path)
      parts_slow = read_zip_parts(slow_path)
      assert_equal parts_slow.keys.sort, parts_fast.keys.sort
      parts_slow.each do |name, bytes|
        next if name == 'docProps/core.xml'
        assert_equal bytes, parts_fast[name], "OOXML part #{name} differed between append_row fast path and write_value"
      end
    end
  end

  def test_ineligible_rows_fall_back_cleanly_and_mix_with_eligible_rows
    Dir.mktmpdir do |dir|
      fast_path = File.join(dir, 'mixed.xlsx')
      slow_path = File.join(dir, 'mixed_ref.xlsx')

      d = Date.new(2026, 12, 15)
      t = Time.utc(2026, 12, 15, 14, 30, 45)
      mixed_rows = [
        ['eligible_1', 1.5, 'plain', 'https://cntral.me/1'],                                 # eligible
        ['pct_row', '99.50000%', 'plain', nil],                                              # ineligible: %
        ['time_row', '14:30:00', 'plain', nil],                                              # ineligible: hh:mm:ss
        ['date_row', d, t, nil],                                                             # ineligible: Date/Time
        ['bool_row', true, false, nil],                                                      # ineligible: Boolean
        ['formula_row', FastExcel::Formula.new('=SUM(B2:B2)'), FastExcel::URL.new('https://cntral.me/u'), nil], # ineligible
        ['mailto_row', 'mailto:support@cntr.al', 'ftp://files.example.com/a', nil],          # ineligible: mailto/ftp
        ['custom_obj', CustomText.new('https://not-a-link.example'), CustomText.new('100%'), nil], # ineligible: Archive::Workbook::Text style
        ['eligible_2', 2.5, 'after_fallbacks', 'https://cntral.me/2']                        # eligible
      ]

      wb_f = FastExcel.open(fast_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_f = wb_f.add_worksheet('Mixed')
      date_f = wb_f.number_format('yyyy-mm-dd')
      time_f = wb_f.number_format('yyyy-mm-dd hh:mm:ss')
      mixed_rows.each do |r|
        fmts = r.map { |v| (time_f if v.is_a?(Time)) || (date_f if v.is_a?(Date)) }
        if fmts.any?
          ws_f.append_row(r, fmts)
        else
          ws_f.append_row(r)
        end
      end
      assert_equal 2, ws_f.fast_rows_written, 'Only the 2 eligible rows should execute fast path'
      assert_equal :no_error, wb_f.close

      wb_s = FastExcel.open(slow_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_s = wb_s.add_worksheet('Mixed')
      date_s = wb_s.number_format('yyyy-mm-dd')
      time_s = wb_s.number_format('yyyy-mm-dd hh:mm:ss')
      mixed_rows.each_with_index do |r, ridx|
        r.each_with_index do |v, cidx|
          fmt = (time_s if v.is_a?(Time)) || (date_s if v.is_a?(Date))
          ws_s.write_value(ridx, cidx, v, fmt)
        end
      end
      assert_equal :no_error, wb_s.close

      pf = read_zip_parts(fast_path)
      ps = read_zip_parts(slow_path)
      assert_equal ps['xl/worksheets/sheet1.xml'], pf['xl/worksheets/sheet1.xml']
    end
  end

  def test_large_strings_grow_fast_buffer_without_corruption
    Dir.mktmpdir do |dir|
      path = File.join(dir, 'bigstr.xlsx')
      s1 = 'A' * 12_000
      s2 = 'B' * 12_000
      s3 = 'C' * 8_000

      wb = FastExcel.open(path, constant_memory: true, compression_level: 1)
      ws = wb.add_worksheet('Big')
      ws.append_row([s1, s2, s3, 123.45])
      assert_equal 1, ws.fast_rows_written
      assert_equal :no_error, wb.close

      xml = read_zip_parts(path)['xl/worksheets/sheet1.xml']
      assert_includes xml, s1
      assert_includes xml, s2
      assert_includes xml, s3
    end
  end

  def test_scaled_decimal_row_matches_ruby_bigdecimal_bit_for_bit
    Dir.mktmpdir do |dir|
      fast_path = File.join(dir, 'scaled_fast.xlsx')
      ref_path  = File.join(dir, 'scaled_ref.xlsx')

      kg_g = 1000.0
      lb_g = 453.59237
      p1 = BigDecimal('33.33333') / 100
      p2 = BigDecimal('66.66667') / 100
      masses = [0.0, -0.0, 1e-12, 0.001999310769603815, 0.1 + 0.2, 1.0 / 3.0, 62.749585358342806, 999999.999999, 1e12] +
               (1..100).map { |i| i * 0.0071234567890123 }

      wb_f = FastExcel.open(fast_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_f = wb_f.add_worksheet('Scaled')
      ws_f.append_row(['Tag', 'C0', 'C1', 'C2', 'C3', 'Total'], wb_f.bold_format)

      pt = FFI::MemoryPointer.new(:uint8, 1)
      pn = FFI::MemoryPointer.new(:double, 1)
      ps = FFI::MemoryPointer.new(:uint64, 1)
      pl = FFI::MemoryPointer.new(:uint32, 1)
      psb = FFI::MemoryPointer.new(:char, 64)
      st = FFI::MemoryPointer.new(:uint8, 1)
      sn = FFI::MemoryPointer.new(:double, 1)
      ss = FFI::MemoryPointer.new(:uint64, 1)
      sl = FFI::MemoryPointer.new(:uint32, 1)
      cp = FFI::MemoryPointer.new(:int32, 2)
      sp = FFI::MemoryPointer.new(:uint64, 2)
      ep = FFI::MemoryPointer.new(:int32, 2)
      [[1, p1], [3, p2]].each_with_index do |(col, pr), k|
        _s, dig, _b, ex = pr.split
        cp.put_int32(k * 4, col)
        sp.put_uint64(k * 8, dig.to_i)
        ep.put_int32(k * 4, ex - dig.bytesize)
      end

      masses.each_with_index do |m, idx|
        tag = format('00%03d', idx)
        psb.put_bytes(0, tag); psb.put_uint8(tag.bytesize, 0)
        pt.put_uint8(0, 2); ps.put_uint64(0, psb.address); pl.put_uint32(0, tag.bytesize)
        st.put_uint8(0, 1); sn.put_float64(0, m * kg_g / lb_g)
        if m == 0.0
          msign = (1.0 / m < 0 ? -1 : 1); msig = 0; mexp = 0
        else
          md = BigDecimal(m, 0); msign, mdig, _mb, mex = md.split
          msig = mdig.to_i; mexp = mex - mdig.bytesize
        end
        z_val = (m * 0 / 100) * kg_g / lb_g
        err = ws_f.write_scaled_decimal_row(
          idx + 1, 1, pt, pn, ps, pl, nil,
          4, msign, msig, mexp, 2, cp, sp, ep, z_val, kg_g, lb_g, nil,
          1, st, sn, ss, sl, nil
        )
        assert_equal :no_error, err
      end
      assert_equal :no_error, wb_f.close

      wb_r = FastExcel.open(ref_path, constant_memory: true, use_zip64: true, compression_level: 1)
      ws_r = wb_r.add_worksheet('Scaled')
      ws_r.append_row(['Tag', 'C0', 'C1', 'C2', 'C3', 'Total'], wb_r.bold_format)
      masses.each_with_index do |m, idx|
        z_val = (m * 0 / 100) * kg_g / lb_g
        md = BigDecimal(m, 0)
        ws_r.write_string(idx + 1, 0, format('00%03d', idx), nil)
        ws_r.write_number(idx + 1, 1, z_val, nil)
        ws_r.write_number(idx + 1, 2, (md * p1).to_f * kg_g / lb_g, nil)
        ws_r.write_number(idx + 1, 3, z_val, nil)
        ws_r.write_number(idx + 1, 4, (md * p2).to_f * kg_g / lb_g, nil)
        ws_r.write_number(idx + 1, 5, m * kg_g / lb_g, nil)
      end
      assert_equal :no_error, wb_r.close

      assert_equal read_zip_parts(ref_path)['xl/worksheets/sheet1.xml'],
                   read_zip_parts(fast_path)['xl/worksheets/sheet1.xml']
    end
  end

  def test_close_error_propagation_and_tmp_cleanup
    bad_wb = FastExcel.open('/nonexistent_dir_fast_excel_test/out.xlsx', constant_memory: true, use_zip64: true, compression_level: 1)
    bad_ws = bad_wb.add_worksheet('Fail')
    bad_ws.append_row(['a', 1])
    err = bad_wb.close
    refute_equal :no_error, err

    tmp_wb = FastExcel.open(constant_memory: true, use_zip64: true, compression_level: 1)
    tmp_dir = File.dirname(tmp_wb.filename)
    tmp_ws = tmp_wb.add_worksheet('Tmp')
    tmp_ws.append_row(['ok', 42])
    assert_equal :no_error, tmp_wb.close
    assert File.exist?(tmp_wb.filename)
    tmp_wb.remove_tmp_folder
    refute Dir.exist?(tmp_dir)
  end

  def test_fork_safety_for_prefork_puma
    skip 'fork not supported on this platform' unless Process.respond_to?(:fork)
    Dir.mktmpdir do |dir|
      # Trigger static table init in parent before fork
      pre = FastExcel.open(File.join(dir, 'parent.xlsx'), constant_memory: true, compression_level: 1)
      pre.add_worksheet('P').append_row(['parent', 1.25])
      assert_equal :no_error, pre.close

      pids = 2.times.map do |idx|
        fork do
          cpath = File.join(dir, "child_#{idx}.xlsx")
          wb = FastExcel.open(cpath, constant_memory: true, use_zip64: true, compression_level: 1)
          ws = wb.add_worksheet('C')
          100.times { |r| ws.append_row(["child_#{idx}_#{r}", r * 0.5]) }
          exit!(1) unless wb.close == :no_error
          exit!(0)
        end
      end

      pids.each do |pid|
        _, st = Process.wait2(pid)
        assert st.success?, "Forked child #{pid} failed"
      end

      2.times do |idx|
        parts = read_zip_parts(File.join(dir, "child_#{idx}.xlsx"))
        assert_includes parts['xl/worksheets/sheet1.xml'], "child_#{idx}_99"
      end
    end
  end

  def test_all_blank_row_and_sparse_dimension_parity
    Dir.mktmpdir do |dir|
      fast_path = File.join(dir, 'fast.xlsx')
      ref_path  = File.join(dir, 'ref.xlsx')

      rows = [
        [nil, 'only_mid', nil],
        [nil, nil, nil],
        [nil, 42, nil]
      ]

      wb = FastExcel.open(fast_path, constant_memory: true, compression_level: 1)
      ws = wb.add_worksheet('Sparse')
      rows.each { |r| ws.append_row(r) }
      assert_equal 3, ws.fast_rows_written
      assert_equal :no_error, wb.close

      rwb = FastExcel.open(ref_path, constant_memory: true)
      rws = rwb.add_worksheet('Sparse')
      rows.each_with_index do |r, ri|
        r.each_with_index { |v, ci| rws.write_value(ri, ci, v) }
      end
      assert_equal :no_error, rwb.close

      fast_xml = read_zip_parts(fast_path)['xl/worksheets/sheet1.xml']
      ref_xml  = read_zip_parts(ref_path)['xl/worksheets/sheet1.xml']
      assert_equal ref_xml, fast_xml
      refute_includes fast_xml, '<row r="2"'
    end
  end

  def test_autofilter_after_fast_rows_including_header_only_and_single_row
    Dir.mktmpdir do |dir|
      # Header-only sheet (0 data rows)
      p0 = File.join(dir, 'af0.xlsx')
      wb0 = FastExcel.open(p0, constant_memory: true, use_zip64: true, compression_level: 1)
      ws0 = wb0.add_worksheet('HeaderOnly')
      ws0.append_row(['Tag #', 'Value'], wb0.bold_format)
      assert_equal :no_error, ws0.autofilter(0, 0, 0, 1)
      assert_equal :no_error, wb0.close
      assert_includes read_zip_parts(p0)['xl/worksheets/sheet1.xml'], '<autoFilter ref="A1:B1"/>'

      # Single data row sheet (2 total rows)
      p1 = File.join(dir, 'af1.xlsx')
      wb1 = FastExcel.open(p1, constant_memory: true, use_zip64: true, compression_level: 1)
      ws1 = wb1.add_worksheet('OneRow')
      ws1.append_row(['Tag #', 'Value'], wb1.bold_format)
      ws1.append_row(['V-1', 1])
      assert_equal :no_error, ws1.autofilter(0, 0, 1, 1)
      assert_equal :no_error, wb1.close
      assert_includes read_zip_parts(p1)['xl/worksheets/sheet1.xml'], '<autoFilter ref="A1:B2"/>'
    end
  end

  def test_seven_digit_row_boundary_across_256kb_buffer
    Dir.mktmpdir do |dir|
      path = File.join(dir, 'row_million.xlsx')
      wb = FastExcel.open(path, constant_memory: true, compression_level: 1)
      ws = wb.add_worksheet('Million')
      # Fill xml_buf close to 256 KB so row 1,000,000 (<row r="1000000">, 17 bytes) hits the boundary
      ws.write_row(999_998, ['a' * 32_767] * 7 + ['z' * 32_345])
      ws.write_row(999_999, ['row_one_million', 1_000_000])
      ws.write_row(1_048_575, ['last_excel_row', 42])
      assert_equal :no_error, wb.close

      xml = read_zip_parts(path)['xl/worksheets/sheet1.xml']
      assert_includes xml, '<row r="999999">'
      assert_includes xml, '<row r="1000000"><c r="A1000000"'
      assert_includes xml, '<row r="1048576"><c r="A1048576"'
    end
  end

  def test_same_row_mixed_writes_preserve_stock_semantics_without_duplicate_rows
    Dir.mktmpdir do |dir|
      p1 = File.join(dir, 'same1.xlsx')
      wb1 = FastExcel.open(p1, constant_memory: true, compression_level: 1)
      ws1 = wb1.add_worksheet('S1')
      ws1.append_row([1])
      ws1.write_row(0, [2])
      ws1.write_value(0, 1, 'B')
      assert_equal :no_error, wb1.close
      xml1 = read_zip_parts(p1)['xl/worksheets/sheet1.xml']
      assert_equal 1, xml1.scan('<row r="1"').size, "Duplicate <row r=\"1\"> in #{xml1}"
      assert_includes xml1, '<c r="A1"><v>2</v></c>'
      assert_includes xml1, '<c r="B1" t="inlineStr"><is><t>B</t></is></c>'

      p2 = File.join(dir, 'same2.xlsx')
      wb2 = FastExcel.open(p2, constant_memory: true, compression_level: 1)
      ws2 = wb2.add_worksheet('S2')
      ws2.write_value(0, 0, 1)
      ws2.write_row(0, [2, 3])
      assert_equal :no_error, wb2.close
      xml2 = read_zip_parts(p2)['xl/worksheets/sheet1.xml']
      assert_equal 1, xml2.scan('<row r="1"').size, "Duplicate <row r=\"1\"> in #{xml2}"
      assert_includes xml2, '<c r="A1"><v>2</v></c><c r="B1"><v>3</v></c>'

      p3 = File.join(dir, 'same3.xlsx')
      wb3 = FastExcel.open(p3, constant_memory: true, compression_level: 1)
      ws3 = wb3.add_worksheet('S3')
      ws3.append_row(['H1', 'H2'])
      ws3.set_row(0, 24.0, wb3.bold_format)
      assert_equal :no_error, wb3.close
      xml3 = read_zip_parts(p3)['xl/worksheets/sheet1.xml']
      assert_equal 1, xml3.scan('<row r="1"').size
      assert_includes xml3, 'ht="24"'
      assert_includes xml3, 'H1'
      assert_includes xml3, 'H2'
    end
  end

  def test_empty_worksheet_with_defined_dimensions_closes_cleanly
    Dir.mktmpdir do |dir|
      path = File.join(dir, 'empty_af.xlsx')
      wb = FastExcel.open(path, constant_memory: true, compression_level: 1)
      ws = wb.add_worksheet('EmptyAF')
      assert_equal :no_error, ws.autofilter(0, 0, 0, 1)
      assert_equal :no_error, wb.close

      xml = read_zip_parts(path)['xl/worksheets/sheet1.xml']
      assert_includes xml, '<sheetData/>'
      assert_includes xml, '<autoFilter ref="A1:B1"/>'
    end
  end

  def test_return_values_and_error_handling_for_write_row_append_row_and_shovel
    Dir.mktmpdir do |dir|
      [true, false].each do |cm|
        path = File.join(dir, "ret_#{cm}.xlsx")
        wb = FastExcel.open(path, constant_memory: cm)
        ws = wb.add_worksheet('Ret')
        fmt = wb.bold_format
        r1 = [1, 2]
        r2 = ['a', 'b']
        r3 = [3, 4]
        assert_same r1, ws.append_row(r1)
        assert_same r2, ws.append_row(r2, fmt)
        assert_same r3, (ws << r3)
        r4 = ['x', 9]
        assert_same r4, ws.write_row(3, r4)
        assert_equal :no_error, wb.close
      end

      # Out-of-range row must raise and not increment fast_rows_written or last_row_number
      path = File.join(dir, 'oor.xlsx')
      wb = FastExcel.open(path, constant_memory: true)
      ws = wb.add_worksheet('OOR')
      ws.append_row(['ok'])
      assert_equal 0, ws.last_row_number
      assert_equal 1, ws.fast_rows_written
      assert_raises(RuntimeError) { ws.write_row(1_048_576, ['missing']) }
      assert_equal 0, ws.last_row_number
      assert_equal 1, ws.fast_rows_written
      assert_equal :no_error, wb.close
    end
  end

  def test_string_length_limit_32767_enforced_on_fast_path
    Dir.mktmpdir do |dir|
      path = File.join(dir, 'strlen.xlsx')
      wb = FastExcel.open(path, constant_memory: true)
      ws = wb.add_worksheet('StrLen')
      ws.text_columns = [0, 999_999] # Upper-bounded safely
      ws.append_row(['a' * 32_767])
      assert_equal 1, ws.fast_rows_written
      # >32,767-char strings bypass the C fast path and match stock fast_excel (rejecting only that cell without aborting the row)
      ws.append_row(['ok1', 'a' * 32_768, 'ok2'])
      assert_equal 1, ws.fast_rows_written
      assert_equal :no_error, wb.close
      xml = read_zip_parts(path)['xl/worksheets/sheet1.xml']
      assert_includes xml, 'ok1'
      assert_includes xml, 'ok2'
      refute_includes xml, 'a' * 32_768
    end
  end

  def test_hyperlink_escaping_fragments_and_authoritative_65530_cap
    Dir.mktmpdir do |dir|
      p_fast = File.join(dir, 'url_fast.xlsx')
      p_ref  = File.join(dir, 'url_ref.xlsx')
      url = 'https://example.com/a b#sect'

      wbf = FastExcel.open(p_fast, constant_memory: true)
      wsf = wbf.add_worksheet('URLs')
      wsf.append_row([url])
      assert_equal 1, wsf.fast_rows_written
      assert_equal :no_error, wbf.close

      wbr = FastExcel.open(p_ref, constant_memory: true)
      wsr = wbr.add_worksheet('URLs')
      wsr.write_value(0, 0, url)
      assert_equal :no_error, wbr.close

      pf = read_zip_parts(p_fast)
      pr = read_zip_parts(p_ref)
      assert_equal pr['xl/worksheets/sheet1.xml'], pf['xl/worksheets/sheet1.xml']
      assert_equal pr['xl/worksheets/_rels/sheet1.xml.rels'], pf['xl/worksheets/_rels/sheet1.xml.rels']
      assert_includes pf['xl/worksheets/_rels/sheet1.xml.rels'], 'https://example.com/a%20b'
      assert_includes pf['xl/worksheets/sheet1.xml'], 'location="sect"'

      # Mixed fast + fallback URLs must cap strictly at 65,530
      p_cap = File.join(dir, 'url_cap.xlsx')
      wbc = FastExcel.open(p_cap, constant_memory: true, compression_level: 1)
      wsc = wbc.add_worksheet('Cap')
      # 6553 rows x 10 URLs = 65,530 URLs via fast path
      ten_urls = Array.new(10) { |i| "https://cntral.me/c/#{i}" }
      6_553.times { wsc.append_row(ten_urls) }
      assert_equal 65_530, Libxlsxwriter.worksheet_get_hlink_count(wsc)
      # Next URL via fallback FastExcel::URL must downgrade to plain string (not 65,531!)
      wsc.append_row([FastExcel::URL.new('https://cntral.me/overflow')])
      assert_equal 65_530, Libxlsxwriter.worksheet_get_hlink_count(wsc)
      assert_equal :no_error, wbc.close
    end
  end

  def test_scaled_decimal_row_validation_dimensions_and_mode_guard
    Dir.mktmpdir do |dir|
      # Non-constant-memory mode rejects without mutating dimensions or last_row_number
      p_non = File.join(dir, 'non_cm.xlsx')
      wb_non = FastExcel.open(p_non, constant_memory: false)
      ws_non = wb_non.add_worksheet('NonCM')
      pt = FFI::MemoryPointer.new(:uint8, 1); pt.put_uint8(0, 1)
      pn = FFI::MemoryPointer.new(:double, 1); pn.put_float64(0, 1.0)
      err = ws_non.write_scaled_decimal_row(
        100, 1, pt, pn, nil, nil, nil,
        0, 1, 0, 0, 0, nil, nil, nil, 0.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      assert_equal :error_feature_not_supported, err
      assert_equal(-1, ws_non.last_row_number)
      assert_equal :no_error, wb_non.close

      # Zero denominator returns parameter validation error (never writes <v>INF</v>)
      p_val = File.join(dir, 'scaled_val.xlsx')
      wb = FastExcel.open(p_val, constant_memory: true, compression_level: 1)
      ws = wb.add_worksheet('Val')
      bt = FFI::MemoryPointer.new(:uint8, 1); bt.put_uint8(0, 3) # blank prefix col 0
      st = FFI::MemoryPointer.new(:uint8, 1); st.put_uint8(0, 3) # blank suffix col 2
      cp = FFI::MemoryPointer.new(:int32, 1); cp.put_int32(0, 0)
      sp = FFI::MemoryPointer.new(:uint64, 1); sp.put_uint64(0, 50)
      ep = FFI::MemoryPointer.new(:int32, 1); ep.put_int32(0, -2)

      bad_err = ws.write_scaled_decimal_row(
        0, 1, bt, nil, nil, nil, nil,
        1, 1, 100, 0, 1, cp, sp, ep, 0.0, 1.0, 0.0, nil,
        1, st, nil, nil, nil, nil
      )
      assert_equal :error_parameter_validation, bad_err
      assert_equal(-1, ws.last_row_number)

      # Zero base_sig must still reject zero denominator and out-of-range offsets
      bad_zero_base_err = ws.write_scaled_decimal_row(
        0, 1, bt, nil, nil, nil, nil,
        1, 1, 0, 0, 1, cp, sp, ep, 0.0, 1.0, 0.0, nil,
        1, st, nil, nil, nil, nil
      )
      assert_equal :error_parameter_validation, bad_zero_base_err
      assert_equal(-1, ws.last_row_number)

      # Valid row with blank prefix (col 0) and blank suffix (col 2) must set dimension B1:B1 (not A1:C1)
      ok_err = ws.write_scaled_decimal_row(
        0, 1, bt, nil, nil, nil, nil,
        1, 1, 100, 0, 1, cp, sp, ep, 0.0, 1.0, 1.0, nil,
        1, st, nil, nil, nil, nil
      )
      assert_equal :no_error, ok_err
      assert_equal :no_error, wb.close
      xml = read_zip_parts(p_val)['xl/worksheets/sheet1.xml']
      assert_includes xml, '<dimension ref="B1"/>'
      refute_includes xml, 'INF'
    end
  end

  def test_read_string_rejects_after_failed_explicit_close
    bad_wb = FastExcel.open('/nonexistent_dir_fast_excel_test/out.xlsx', constant_memory: true)
    bad_wb.add_worksheet('Fail').append_row(['a', 1])
    err = bad_wb.close
    refute_equal :no_error, err
    assert_raises(RuntimeError) { bad_wb.read_string }
  end

  def test_dispose_and_abandoned_workbook_cleanup_and_inherited_fork_safety
    # Deterministic dispose and free clean tmp dir and release native pointer strictly once (no double free on GC)
    wb = FastExcel.open(constant_memory: true, compression_level: 1)
    tmp_dir = File.dirname(wb.filename)
    ws = wb.add_worksheet('Abandon')
    # Write >300 KB so background deflate pthread actually spawns
    50.times { ws.append_row(['x' * 8_000]) }
    wb.dispose
    wb.dispose # idempotent
    wb.free    # idempotent after dispose
    refute Dir.exist?(tmp_dir)
    assert_raises(RuntimeError) { wb.read_string }

    # Explicit free followed by GC must not double-free
    wb_free = FastExcel.open(constant_memory: true, compression_level: 1)
    free_dir = File.dirname(wb_free.filename)
    wb_free.add_worksheet('FreeTest').append_row(['ok', 1])
    wb_free.free
    wb_free.free
    refute Dir.exist?(free_dir)
    wb_free = nil
    3.times { GC.start }

    # Inherited open workbook across fork() must not hang, corrupt parent deflate stream,
    # or delete parent's temporary folder.
    skip 'fork not supported on this platform' unless Process.respond_to?(:fork)
    Dir.mktmpdir do |dir|
      fd_base = Dir.children('/dev/fd').size rescue 0
      p_parent = File.join(dir, 'parent_open.xlsx')
      wb_p = FastExcel.open(p_parent, constant_memory: true, compression_level: 1)
      ws_p = wb_p.add_worksheet('Open')
      # Write deterministic incompressible rows so >64 KB of compressed bytes actually flush
      # to optimize_tmpfile BEFORE fork (verifying child cleanup neither corrupts nor leaks fd).
      rng = Random.new(12_345)
      incompressible = Array.new(80) { |idx| "before_fork_#{idx}_#{rng.bytes(3_000).unpack1('H*')}" }
      incompressible.each_with_index { |txt, idx| ws_p.append_row([txt, idx * 1.5]) }

      # Also test an anonymous tmp_file workbook whose temp dir belongs to parent
      wb_anon = FastExcel.open(constant_memory: true, compression_level: 1)
      anon_dir = File.dirname(wb_anon.filename)
      ws_anon = wb_anon.add_worksheet('Anon')
      incompressible.each_with_index { |txt, idx| ws_anon.append_row(["anon_#{txt}", idx]) }

      pid = fork do
        # Child must reject close without hanging, corrupting parent's compressed tmpfile, or leaking fds
        err = wb_p.close
        wb_p.dispose
        begin
          wb_anon.read_string
        rescue RuntimeError
          # expected: inherited workbook cannot close/read_string in child
        end
        wb_anon.dispose
        fd_after = Dir.children('/dev/fd').size rescue 0
        # Any inherited optimize_tmpfile descriptors must be closed (back to pre-open fd_base)
        fd_ok = (fd_base == 0) || (fd_after <= fd_base)
        exit!((err != :no_error && fd_ok) ? 0 : 1)
      end

      deadline = Process.clock_gettime(Process::CLOCK_MONOTONIC) + 5.0
      status = nil
      while Process.clock_gettime(Process::CLOCK_MONOTONIC) < deadline
        res = Process.waitpid2(pid, Process::WNOHANG)
        if res
          status = res[1]
          break
        end
        sleep 0.02
      end
      if status.nil?
        Process.kill('KILL', pid) rescue nil
        Process.waitpid(pid) rescue nil
        flunk 'Child hung closing inherited open constant_memory workbook across fork()'
      end
      assert status.success?, 'Child should reject closing inherited workbook cleanly'

      # Parent's temp dir must still exist after child dispose/read_string
      assert Dir.exist?(anon_dir), 'Child cleanup must not delete parent temporary directory'

      # Parent appends more rows, closes, and decompresses BOTH workbooks cleanly
      ws_p.append_row(['after_fork_parent', 999.25])
      assert_equal :no_error, wb_p.close
      xml_p = read_zip_parts(p_parent)['xl/worksheets/sheet1.xml']
      assert_includes xml_p, 'before_fork_0_'
      assert_includes xml_p, 'before_fork_79_'
      assert_includes xml_p, 'after_fork_parent'

      ws_anon.append_row(['anon_after_fork', 777])
      bytes_anon = wb_anon.read_string
      refute Dir.exist?(anon_dir), 'Parent read_string should remove its own temp directory'
      p_anon_check = File.join(dir, 'anon_check.xlsx')
      File.binwrite(p_anon_check, bytes_anon)
      xml_anon = read_zip_parts(p_anon_check)['xl/worksheets/sheet1.xml']
      assert_includes xml_anon, 'anon_before_fork_0_'
      assert_includes xml_anon, 'anon_after_fork'
      assert_operator File.size(p_parent), :>, 100_000, 'Pre-fork incompressible fixture must produce substantial compressed data'
    end
  end

  def test_round3_edge_cases_same_row_after_scaled_url_cap_write_numbers_and_open_errors
    Dir.mktmpdir do |dir|
      # 1. Same-row writes after scaled decimal row reject cleanly (no silent data loss or set_row NULL deref)
      p1 = File.join(dir, 'after_scaled.xlsx')
      wb1 = FastExcel.open(p1, constant_memory: true, compression_level: 1)
      ws1 = wb1.add_worksheet('AfterScaled')
      assert_equal :no_error, ws1.write_scaled_decimal_row(
        0, 0, nil, nil, nil, nil, nil,
        1, 1, 0, 0, 0, nil, nil, nil, 50.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      assert_equal :error_worksheet_index_out_of_range, ws1.write_numbers(0, 1, [99.0])
      assert_equal :error_worksheet_index_out_of_range, ws1.write_value(0, 2, 'lost')
      assert_equal :error_worksheet_index_out_of_range, ws1.set_row(0, 20.0, nil)
      assert_equal :error_parameter_validation, ws1.write_numbers(1, 0, [Float::INFINITY])
      assert_equal :error_parameter_validation, ws1.write_numbers(1, 0, [Float::NAN])
      assert_equal :error_parameter_validation, ws1.write_scaled_decimal_row(
        1, 0, nil, nil, nil, nil, nil,
        0, 1, 0, 0, 1, nil, nil, nil, 0.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      assert_equal :no_error, ws1.autofilter(0, 0, 0, 0)
      assert_equal :no_error, wb1.close

      # 2. Empty string edges do not inflate dimensions
      p2 = File.join(dir, 'empty_edges.xlsx')
      wb2 = FastExcel.open(p2, constant_memory: true, compression_level: 1)
      ws2 = wb2.add_worksheet('Edges')
      ws2.append_row(['', 'B1_ONLY', ''])
      assert_equal :no_error, wb2.close
      assert_includes read_zip_parts(p2)['xl/worksheets/sheet1.xml'], '<dimension ref="B1"/>'

      # 3. Overflow FastExcel::URL renders the actual URL string (not Ruby object inspect)
      #    and 65,529 committed + 1 pending rejects direct write_url
      p3 = File.join(dir, 'url_overflow_text.xlsx')
      wb3 = FastExcel.open(p3, constant_memory: true, compression_level: 1)
      ws3 = wb3.add_worksheet('UrlText')
      ten_urls = Array.new(10) { |i| "https://cntral.me/u/#{i}" }
      6_552.times { ws3.append_row(ten_urls) }
      ws3.append_row(ten_urls[0, 9]) # 65,529 committed once next row flushes it
      ws3.append_row(['https://cntral.me/u/65530']) # 1 pending (total 65,530)
      assert_equal :error_worksheet_max_number_urls_exceeded, ws3.write_url(6_554, 0, 'https://cntral.me/u/65531', nil)
      ws3.append_row([FastExcel::URL.new('https://cntral.me/u/overflow_label')])
      assert_equal 65_530, Libxlsxwriter.worksheet_get_hlink_count(ws3)
      assert_equal :no_error, wb3.close
      xml3 = read_zip_parts(p3)['xl/worksheets/sheet1.xml']
      assert_includes xml3, 'https://cntral.me/u/overflow_label'
      refute_includes xml3, '#<FastExcel::URL'

      # 4. Invalid FastExcel.open options raise before allocating/leaking native workbook
      assert_raises(RuntimeError) { FastExcel.open(File.join(dir, 'bad1.xlsx'), default_format: 123) }
      assert_raises(TypeError) { FastExcel.open(File.join(dir, 'bad2.xlsx'), compression_level: '1') }

      # 5. Mixed fallback oversized string/URL (>32,767 chars) matches stock fast_excel (rejects only that cell without aborting),
      #    2,080-char URL preserved as text, non-finite floats raise, and rejected URL does not consume hyperlink capacity
      p4 = File.join(dir, 'mixed_r4.xlsx')
      wb4 = FastExcel.open(p4, constant_memory: true, compression_level: 1)
      ws4 = wb4.add_worksheet('MixedR4')
      ws4.append_row([true, 'a' * 32_768])
      ws4.append_row([1, 'https://example.com/' + ('a' * 32_750)])
      assert_raises(RuntimeError) { ws4.append_row([1.0, Float::INFINITY, Float::NAN]) }
      long_url = 'https://example.com/' + ('u' * 2_060)
      ws4.append_row([1, long_url, 'after'])
      assert_equal :no_error, wb4.close
      xml4 = read_zip_parts(p4)['xl/worksheets/sheet1.xml']
      assert_includes xml4, long_url
      refute_includes xml4, 'a' * 32_768
      refute_includes xml4, 'INF'
      refute_includes xml4, 'NAN'

      # Rejected same-row URL at 65,529 links must not consume capacity for the next valid link
      p5 = File.join(dir, 'url_reject_cap.xlsx')
      wb5 = FastExcel.open(p5, constant_memory: true, compression_level: 1)
      ws5 = wb5.add_worksheet('RejCap')
      6_552.times { ws5.append_row(ten_urls) }
      ws5.append_row(ten_urls[0, 9]) # 65,529 links (row 6552)
      assert_equal :no_error, ws5.write_scaled_decimal_row(
        6_553, 0, nil, nil, nil, nil, nil,
        1, 1, 0, 0, 0, nil, nil, nil, 1.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      assert_equal :error_worksheet_index_out_of_range, ws5.write_value(6_553, 1, 'https://cntral.me/rejected_same_row')
      ws5.append_row(['https://cntral.me/valid_65530'])
      assert_equal 65_530, Libxlsxwriter.worksheet_get_hlink_count(ws5)
      assert_equal :no_error, wb5.close
    end
  end

  def test_round5_decimal_overflow_fragment_urls_escaped_cap_and_boolean_fast_stream
    Dir.mktmpdir do |dir|
      # 1. BigDecimal("1e400") and Integer 10**400 overflow to Infinity and must reject cleanly (never emit <v>INF</v>)
      p1 = File.join(dir, 'overflow_num.xlsx')
      wb1 = FastExcel.open(p1, constant_memory: true, compression_level: 1)
      ws1 = wb1.add_worksheet('Overflow')
      assert_raises(RuntimeError) { ws1.append_row([BigDecimal('1e400')]) }
      assert_raises(RuntimeError) { ws1.append_row([BigDecimal('-1e400')]) }
      assert_raises(RuntimeError) { ws1.append_row([10**400]) }
      # Rejected mixed fallback rows must NOT persist partial cells or advance last_row_number
      assert_raises(RuntimeError) { ws1.append_row([123, Float::INFINITY]) }
      assert_raises(RuntimeError) { ws1.append_row([123, FastExcel::URL.new('')]) }
      assert_raises(RuntimeError) { ws1.append_row([123, FastExcel::Formula.new(nil)]) }
      assert_raises(TypeError) { ws1.append_row([123, FastExcel::Formula.new(42)]) }
      assert_raises(TypeError) { ws1.append_row([123, 'bad_fmt'], [nil, :not_a_format]) }
      assert_raises(ArgumentError) { ws1.append_row([123, "abc\0def"]) }
      assert_raises(RuntimeError) { ws1.write_row(1_048_576, [nil]) }
      assert_equal(-1, ws1.last_row_number)
      assert_equal :error_worksheet_index_out_of_range,
                   Libxlsxwriter.worksheet_write_row_fast(ws1, 1_048_576, 1, FFI::MemoryPointer.new(:uint8, 1).tap { |p| p.put_uint8(0, 3) }, nil, nil, nil, nil)
      assert_equal :error_worksheet_index_out_of_range,
                   ws1.write_scaled_decimal_row(1_048_576, 0, nil, nil, nil, nil, nil, 0, 1, 0, 0, 0, nil, nil, nil, 0.0, 1.0, 1.0, nil, 0, nil, nil, nil, nil, nil)
      # Native bulk string with embedded NUL must reject cleanly (no silent truncation)
      nul_str = FFI::MemoryPointer.from_string('abc')
      nul_buf = FFI::MemoryPointer.new(:char, 8)
      nul_buf.put_bytes(0, "abc\0def\0")
      nul_t = FFI::MemoryPointer.new(:uint8, 1).tap { |p| p.put_uint8(0, 2) }
      nul_s = FFI::MemoryPointer.new(:uint64, 1).tap { |p| p.put_uint64(0, nul_buf.address) }
      nul_l = FFI::MemoryPointer.new(:uint32, 1).tap { |p| p.put_uint32(0, 7) }
      assert_equal :error_parameter_validation,
                   Libxlsxwriter.worksheet_write_row_fast(ws1, 0, 1, nul_t, nil, nul_s, nul_l, nil)
      assert_equal(-1, ws1.last_row_number)
      _ = nul_str
      assert_equal :error_parameter_validation, ws1.write_value(0, 0, BigDecimal('1e400'))
      assert_equal :error_parameter_validation, ws1.write_value(0, 0, 10**400)
      assert_equal :error_parameter_validation, ws1.write_number(0, 0, BigDecimal('1e400'), nil)
      assert_equal :error_parameter_validation, ws1.write_number(0, 0, 10**400, nil)
      assert_equal :error_parameter_validation, ws1.write_number(0, 0, Float::INFINITY, nil)
      assert_equal :error_parameter_validation, ws1.write_number(0, 0, Float::NAN, nil)
      assert_equal :error_parameter_validation, ws1.write_formula_num(0, 0, '=1/0', nil, Float::INFINITY)
      assert_equal :error_parameter_validation, ws1.write_formula_num(0, 0, '=0/0', nil, Float::NAN)
      bad_dt = Libxlsxwriter::Datetime.new
      bad_dt[:year] = 2025; bad_dt[:month] = 1; bad_dt[:day] = 1; bad_dt[:sec] = Float::NAN
      assert_equal :error_parameter_validation, ws1.write_datetime(0, 0, bad_dt, nil)
      ws1.append_row(['ok', 42.5, true, false])
      assert_equal 0, ws1.last_row_number
      assert_equal :error_worksheet_index_out_of_range, ws1.write_numbers(0, 65_536, [777.0])
      assert_equal :error_worksheet_index_out_of_range, ws1.write_numbers(5, 16_383, [555.0, 666.0])
      # Native overflow-safe check: first_col=1, count=UINT32_MAX must reject range before reading values
      assert_equal :error_worksheet_index_out_of_range,
                   Libxlsxwriter.worksheet_write_numbers(ws1, 0, 1, FFI::MemoryPointer.new(:double, 1), 0xFFFF_FFFF, nil)
      # Single-pass Enumerator reusing one mutable String buffer must preserve both AA and BB
      reused_buf_enum = Enumerator.new do |y|
        buf = String.new
        %w[enum_a enum_b].each { |tok| buf.replace(tok); y << buf }
      end
      ws1.append_row(reused_buf_enum)
      # Block-only Enumerable (raises if each called without block) must also succeed
      block_only = Object.new
      def block_only.each
        raise LocalJumpError unless block_given?
        yield 'blk_a'
        yield 'blk_b'
      end
      ws1.append_row(block_only)
      # Mutable Formula & URL buffers yielded from an Enumerator must snapshot distinct values
      mut_fml_enum = Enumerator.new do |y|
        buf = String.new
        %w[1+1 2+2].each { |expr| buf.replace(expr); y << FastExcel::Formula.new(buf) }
      end
      ws1.append_row(mut_fml_enum)
      mut_url_enum = Enumerator.new do |y|
        buf = String.new
        %w[https://cntral.me/r11/1 https://cntral.me/r11/2].each { |u| buf.replace(u); y << FastExcel::URL.new(buf) }
      end
      ws1.append_row(mut_url_enum)
      # Multi-argument Enumerator must preserve Ruby array-yield semantics ([11, 12], [21, 22])
      multi_arg_enum = Enumerator.new do |y|
        y.yield(11, 12)
        y.yield(21, 22)
      end
      ws1.append_row(multi_arg_enum)
      ws1.append_row(['still_appendable', 99.0])
      assert_equal :no_error, wb1.close
      xml1 = read_zip_parts(p1)['xl/worksheets/sheet1.xml']
      refute_includes xml1, 'INF'
      refute_includes xml1, 'NAN'
      refute_includes xml1, '123'
      refute_includes xml1, '777'
      refute_includes xml1, 'XFD6'
      assert_includes xml1, '<c r="A1" t="inlineStr"><is><t>ok</t></is></c>'
      assert_includes xml1, '<c r="A2" t="inlineStr"><is><t>enum_a</t></is></c>'
      assert_includes xml1, '<c r="B2" t="inlineStr"><is><t>enum_b</t></is></c>'
      assert_includes xml1, '<c r="A3" t="inlineStr"><is><t>blk_a</t></is></c>'
      assert_includes xml1, '<c r="B3" t="inlineStr"><is><t>blk_b</t></is></c>'
      assert_includes xml1, '<f>1+1</f>'
      assert_includes xml1, '<f>2+2</f>'
      assert_includes xml1, 'https://cntral.me/r11/1'
      assert_includes xml1, 'https://cntral.me/r11/2'
      assert_includes xml1, '[11, 12]'
      assert_includes xml1, '[21, 22]'
      assert_includes xml1, 'still_appendable'

      # Native fallback (constant_memory: false) must respect explicit str_lens (no over-read past slen)
      p_len = File.join(dir, 'explicit_len_fallback.xlsx')
      wb_len = FastExcel.open(p_len, constant_memory: false)
      ws_len = wb_len.add_worksheet('LenFB')
      sbuf = FFI::MemoryPointer.new(:char, 3)
      sbuf.put_bytes(0, 'abc') # exact 3-byte allocation with NO trailing NUL
      ubuf = FFI::MemoryPointer.new(:char, 20)
      ubuf.put_bytes(0, 'https://cntral.me/ok') # exact 20-byte allocation with NO trailing NUL
      tptr = FFI::MemoryPointer.new(:uint8, 2).tap { |p| p.put_array_of_uint8(0, [2, 4]) }
      sptr = FFI::MemoryPointer.new(:uint64, 2).tap { |p| p.put_array_of_uint64(0, [sbuf.address, ubuf.address]) }
      lptr = FFI::MemoryPointer.new(:uint32, 2).tap { |p| p.put_array_of_uint32(0, [3, 20]) }
      assert_equal :no_error, Libxlsxwriter.worksheet_write_row_fast(ws_len, 0, 2, tptr, nil, sptr, lptr, nil)
      assert_equal :no_error, wb_len.close
      parts_len = read_zip_parts(p_len)
      sst_xml = parts_len['xl/sharedStrings.xml'] || parts_len['xl/worksheets/sheet1.xml']
      assert_includes sst_xml, '<t>abc</t>'
      assert_includes parts_len['xl/worksheets/_rels/sheet1.xml.rels'], 'Target="https://cntral.me/ok"'

      # Native streaming (constant_memory: true) must respect explicit str_lens for control-char strings & URLs
      p_slen = File.join(dir, 'explicit_len_stream.xlsx')
      wb_slen = FastExcel.open(p_slen, constant_memory: true, compression_level: 1)
      ws_slen = wb_slen.add_worksheet('LenStream')
      cbuf = FFI::MemoryPointer.from_string("a\x01bDEF")
      u2buf = FFI::MemoryPointer.from_string('https://cntral.me/okTRAILING')
      tsptr = FFI::MemoryPointer.new(:uint8, 2).tap { |p| p.put_array_of_uint8(0, [2, 4]) }
      ssptr = FFI::MemoryPointer.new(:uint64, 2).tap { |p| p.put_array_of_uint64(0, [cbuf.address, u2buf.address]) }
      lsptr = FFI::MemoryPointer.new(:uint32, 2).tap { |p| p.put_array_of_uint32(0, [3, 20]) }
      assert_equal :no_error, Libxlsxwriter.worksheet_write_row_fast(ws_slen, 0, 2, tsptr, nil, ssptr, lsptr, nil)
      assert_equal :no_error, Libxlsxwriter.worksheet_write_scaled_decimal_row(
        ws_slen, 1, 2, tsptr, nil, ssptr, lsptr, nil,
        0, 1, 0, 0, 0, nil, nil, nil, 0.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      assert_equal :no_error, wb_slen.close
      parts_slen = read_zip_parts(p_slen)
      s_xml = parts_slen['xl/worksheets/sheet1.xml']
      assert_includes s_xml, '<c r="A1" t="inlineStr"><is><t>a_x0001_b</t></is></c>'
      assert_includes s_xml, '<c r="A2" t="inlineStr"><is><t>a_x0001_b</t></is></c>'
      refute_includes s_xml, 'a_x0001_bDEF'
      assert_includes parts_slen['xl/worksheets/_rels/sheet1.xml.rels'], 'Target="https://cntral.me/ok"'
      refute_includes parts_slen['xl/worksheets/_rels/sheet1.xml.rels'], 'TRAILING'

      # Reused Formula/URL wrappers (with reassigned frozen strings) & multi-arg yields with mutable Strings
      p_r12 = File.join(dir, 'reused_wrappers_and_multiarg.xlsx')
      wb_r12 = FastExcel.open(p_r12, constant_memory: true, compression_level: 1)
      ws_r12 = wb_r12.add_worksheet('R12')
      reused_fml = FastExcel::Formula.new('3+3'.freeze)
      reused_url = FastExcel::URL.new('https://cntral.me/u1'.freeze)
      ws_r12.append_row(Enumerator.new { |y| y << reused_fml; reused_fml.fml = '4+4'.freeze; y << reused_fml })
      ws_r12.append_row(Enumerator.new { |y| y << reused_url; reused_url.url = 'https://cntral.me/u2'.freeze; y << reused_url })
      mbuf = +'AA'
      ws_r12.append_row(Enumerator.new { |y| y.yield(mbuf, 42); mbuf.replace('BB'); y.yield(mbuf, 42) })
      # Reused custom text objects (preserving text-only semantics, e.g. '99%') & cyclic arrays
      ctext = CustomText.new('AA')
      ws_r12.append_row(Enumerator.new { |y| y << ctext; ctext.text = '99%'; y << ctext })
      cyc = [+'C1']
      cyc << cyc
      ws_r12.append_row(Enumerator.new { |y| y << cyc; cyc[0].replace('C2'); y << cyc })
      # Enumerator exceeding 16,384 columns must reject immediately on the 16,385th item (bounded memory)
      yielded_count = 0
      assert_raises(RuntimeError) do
        ws_r12.append_row(Enumerator.new { |y| 20_000.times { yielded_count += 1; y << 'x' } })
      end
      assert_equal 16_385, yielded_count
      # Invalid UTF-8 AND non-UTF-8 binary high bytes rejected atomically (plain AND text_columns)
      bad_utf8 = "\xFF".dup.force_encoding('UTF-8')
      bad_bin  = "\xFF".b
      prev_row = ws_r12.last_row_number
      assert_raises(ArgumentError) { ws_r12.append_row(['ok_before_bad', bad_utf8]) }
      assert_raises(ArgumentError) { ws_r12.append_row(['ok_before_bin', bad_bin]) }
      assert_equal prev_row, ws_r12.last_row_number
      # Fallback Array row must call custom object #to_s only once (no partial commit if 2nd call would raise)
      one_shot_calls = 0
      one_shot = Object.new
      one_shot.define_singleton_method(:to_s) do
        one_shot_calls += 1
        raise 'called to_s twice!' if one_shot_calls > 1
        'once_only_text'
      end
      ws_r12.append_row(['prefix_ok', one_shot])
      assert_equal 1, one_shot_calls
      # Zero-base scaled decimal row with nonzero default must still overwrite active columns with 0
      off_ptr = FFI::MemoryPointer.new(:int32, 1).tap { |p| p.put_int32(0, 0) }
      fsig_ptr = FFI::MemoryPointer.new(:uint64, 1).tap { |p| p.put_uint64(0, 5) }
      fexp_ptr = FFI::MemoryPointer.new(:int32, 1).tap { |p| p.put_int32(0, -1) }
      assert_equal :no_error, Libxlsxwriter.worksheet_write_scaled_decimal_row(
        ws_r12, ws_r12.last_row_number + 1,
        0, nil, nil, nil, nil, nil,
        2, 1, 0, 0, 1, off_ptr, fsig_ptr, fexp_ptr, 50.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      # Reused mutable Time + OneShotNumber < Numeric + invalid UTF-8/binary in text_columns
      ws_r12_time = wb_r12.add_worksheet('R14Time')
      ws_r12_time.text_columns = [0, 1]
      mut_time = Time.utc(2026, 1, 1, 0, 0, 0)
      ws_r12_time.append_row(Enumerator.new { |y| y << mut_time; mut_time.localtime('+02:00'); y << mut_time })
      prev_trow = ws_r12_time.last_row_number
      assert_raises(ArgumentError) { ws_r12_time.append_row(['ok_t_bad', bad_utf8]) }
      assert_raises(ArgumentError) { ws_r12_time.append_row(['ok_t_bin', bad_bin]) }
      assert_equal prev_trow, ws_r12_time.last_row_number
      one_shot_num_cls = Class.new(Numeric) do
        attr_reader :calls
        def initialize; @calls = 0; end
        def to_s
          @calls += 1
          raise 'OneShotNumber#to_s called twice!' if @calls > 1
          '42_once'
        end
      end
      one_shot_num = one_shot_num_cls.new
      ws_r12_time.append_row([true, one_shot_num])
      assert_equal 1, one_shot_num.calls
      # Forced text_columns handles both true and false as text strings
      ws_r12_time.append_row([true, false])
      # Ordinary custom Numeric subclass in non-text column calls #to_f only once (no partial commit)
      one_shot_f_cls = Class.new(Numeric) do
        attr_reader :calls
        def initialize; @calls = 0; end
        def to_f
          @calls += 1
          raise 'OneShotFloat#to_f called twice!' if @calls > 1
          12.5
        end
      end
      ws_r12_num = wb_r12.add_worksheet('R16Num')
      osf = one_shot_f_cls.new
      ws_r12_num.append_row(['ok_num', osf])
      assert_equal 1, osf.calls
      # Native bulk C APIs must reject invalid UTF-8 bytes before any worksheet mutation
      bad_c = FFI::MemoryPointer.new(:uint8, 1).tap { |p| p.put_uint8(0, 0xFF) }
      bt_ptr = FFI::MemoryPointer.new(:uint8, 1).tap { |p| p.put_uint8(0, 2) }
      bs_ptr = FFI::MemoryPointer.new(:uint64, 1).tap { |p| p.put_uint64(0, bad_c.address) }
      bl_ptr = FFI::MemoryPointer.new(:uint32, 1).tap { |p| p.put_uint32(0, 1) }
      assert_equal :error_parameter_validation, Libxlsxwriter.worksheet_write_row_fast(ws_r12_num, 1, 1, bt_ptr, nil, bs_ptr, bl_ptr, nil)
      assert_equal :error_parameter_validation, Libxlsxwriter.worksheet_write_scaled_decimal_row(
        ws_r12_num, 1, 1, bt_ptr, nil, bs_ptr, bl_ptr, nil,
        0, 1, 0, 0, 0, nil, nil, nil, 0.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      # XML 1.0 non-characters U+FFFE / U+FFFF rejected in BOTH Ruby and native bulk C APIs
      assert_raises(ArgumentError) { ws_r12_num.append_row(["bad\uFFFFxml"]) }
      assert_raises(ArgumentError) { ws_r12_time.append_row(["bad\uFFFExml", "ok"]) }
      uffff = FFI::MemoryPointer.from_string("a\uFFFFb")
      bs_ptr.put_uint64(0, uffff.address)
      bl_ptr.put_uint32(0, "a\uFFFFb".bytesize)
      assert_equal :error_parameter_validation, Libxlsxwriter.worksheet_write_row_fast(ws_r12_num, 1, 1, bt_ptr, nil, bs_ptr, bl_ptr, nil)
      assert_equal :error_parameter_validation, Libxlsxwriter.worksheet_write_scaled_decimal_row(
        ws_r12_num, 1, 1, bt_ptr, nil, bs_ptr, bl_ptr, nil,
        0, 1, 0, 0, 0, nil, nil, nil, 0.0, 1.0, 1.0, nil,
        0, nil, nil, nil, nil, nil
      )
      # Literal _xHHHH_ AND boundary _x005F\x01 escape sequences remain strictly distinct from \x01
      ws_r12_num.append_row(["a\x01b", "a_x0001_b", "a_x005F\x01b"])
      # Oversized string row bypasses C fast path without growing FFI staging buffer and matches stock fast_excel (rejecting oversized cells without aborting)
      big_s = 'a' * 1_048_576
      prev_cap = ws_r12_num.instance_variable_get(:@fr_sb_cap)
      ws_r12_num.append_row([big_s, 'after_big'])
      assert_equal prev_cap, ws_r12_num.instance_variable_get(:@fr_sb_cap)
      # Invalid UTF-8 Enumerator still stops on yield #1 without advancing last_row_number
      enum_bad_yields = 0
      prev_num_row = ws_r12_num.last_row_number
      assert_raises(ArgumentError) do
        ws_r12_num.append_row(Enumerator.new { |y| 1024.times { enum_bad_yields += 1; y << "bad\0cell" } })
      end
      assert_equal 1, enum_bad_yields
      assert_equal prev_num_row, ws_r12_num.last_row_number
      # Oversized percentage-shaped string skips PERCENT_REGEX and rejects only that cell without aborting (including 9*32767+"%" which would overflow to Infinity)
      ws_r12_num.append_row([('0' * 40_000) + '1%', 'after_big_pct'])
      ws_r12_num.append_row(['before_inf_pct', ('9' * 32_767) + '%', 'after_inf_pct'])
      # Mutating formats array during Enumerator enumeration uses the snapshotted validated formats (atomic)
      mut_formats = [nil, nil]
      ws_r12_num.append_row(Enumerator.new { |y| y << 'fmt_a'; y << 'fmt_b'; mut_formats[1] = :bad }, mut_formats)
      # Mutating Array values during fallback preparation to exceed 16,384 columns rejects atomically
      growing_row = Array.new(16_384, 1)
      growing_row[0] = Class.new(Numeric) { define_method(:to_f) { growing_row << 2; 1.0 } }.new
      prev_grow_row = ws_r12_num.last_row_number
      assert_raises(RuntimeError) { ws_r12_num.append_row(growing_row) }
      assert_equal prev_grow_row, ws_r12_num.last_row_number
      # Mutable Money / Alchemist::NumericConversion wrappers snapshot once during preparation
      defined_money = defined?(::Money)
      unless defined_money
        Object.const_set(:Money, Struct.new(:amount) { def to_d; amount; end })
      end
      begin
        mut_money = ::Money.new(10.0)
        ws_r12_num.append_row(Enumerator.new { |y| y << mut_money; mut_money.amount = 20.0; y << mut_money })
        bad_money = ::Money.new(10.0)
        prev_m_row = ws_r12_num.last_row_number
        assert_raises(RuntimeError) do
          ws_r12_num.append_row(Enumerator.new { |y| y << 99; bad_money.amount = Float::INFINITY; y << bad_money })
        end
        assert_equal prev_m_row, ws_r12_num.last_row_number
      ensure
        Object.send(:remove_const, :Money) unless defined_money
      end
      assert_equal :no_error, wb_r12.close
      parts_r12 = read_zip_parts(p_r12)
      xml_r12 = parts_r12['xl/worksheets/sheet1.xml']
      xml_r12_time = parts_r12['xl/worksheets/sheet2.xml']
      xml_r12_num = parts_r12['xl/worksheets/sheet3.xml']
      refute_includes xml_r12, 'ok_before_bad'
      refute_includes xml_r12, 'ok_before_bin'
      refute_includes xml_r12_time, 'ok_t_bad'
      refute_includes xml_r12_time, 'ok_t_bin'
      assert_includes xml_r12, '<t>once_only_text</t>'
      assert_includes xml_r12_time, '2026-01-01 00:00:00 UTC'
      assert_includes xml_r12_time, '2026-01-01 02:00:00 +0200'
      assert_includes xml_r12_time, '<t>42_once</t>'
      assert_includes xml_r12_time, '<c r="A3" t="inlineStr"><is><t>true</t></is></c><c r="B3" t="inlineStr"><is><t>false</t></is></c>'
      assert_includes xml_r12_num, '<c r="B1"><v>12.5</v></c>'
      assert_includes xml_r12_num, '<c r="A2" t="inlineStr"><is><t>a_x0001_b</t></is></c><c r="B2" t="inlineStr"><is><t>a_x005F_x0001_b</t></is></c><c r="C2" t="inlineStr"><is><t>a_x005F_x005F_x0001_b</t></is></c>'
      assert_includes xml_r12_num, '<v>10</v>'
      assert_includes xml_r12_num, '<v>20</v>'
      refute_includes xml_r12_num, '<v>99</v>'
      assert_includes xml_r12, '<f>3+3</f>'
      assert_includes xml_r12, '<f>4+4</f>'
      assert_includes xml_r12, 'https://cntral.me/u1'
      assert_includes xml_r12, 'https://cntral.me/u2'
      assert_includes xml_r12, '["AA", 42]'
      assert_includes xml_r12, '["BB", 42]'
      assert_includes xml_r12, '<c r="A4" t="inlineStr"><is><t>AA</t></is></c>'
      assert_includes xml_r12, '<c r="B4" t="inlineStr"><is><t>99%</t></is></c>'
      assert_includes xml_r12, '["C1", [...]]'
      assert_includes xml_r12, '["C2", [...]]'
      assert_includes xml_r12, '<c r="A7"><v>0</v></c><c r="B7"><v>50</v></c>'
      assert_includes xml1, '<c r="C1" t="b"><v>1</v></c>'
      assert_includes xml1, '<c r="D1" t="b"><v>0</v></c>'

      # 2. Fragment-bearing 2,080-char HTTPS URL must downgrade to plain text; 32,768-char mailto:#... must raise
      p2 = File.join(dir, 'fragment_urls.xlsx')
      wb2 = FastExcel.open(p2, constant_memory: true, compression_level: 1)
      ws2 = wb2.add_worksheet('FragUrl')
      frag_2080 = 'https://example.com/#' + ('a' * (2_080 - 'https://example.com/#'.length))
      assert_equal 2_080, frag_2080.length
      ws2.append_row([frag_2080])
      ws2.append_row([FastExcel::URL.new(frag_2080)])
      mailto_32768 = 'mailto:a@example.com#' + ('b' * (32_768 - 'mailto:a@example.com#'.length))
      assert_equal 32_768, mailto_32768.length
      ws2.append_row([mailto_32768])
      ws2.append_row([FastExcel::URL.new(mailto_32768)])
      assert_equal 0, Libxlsxwriter.worksheet_get_hlink_count(ws2)
      assert_equal :no_error, wb2.close
      parts2 = read_zip_parts(p2)
      assert_includes parts2['xl/worksheets/sheet1.xml'], frag_2080
      refute_includes parts2['xl/worksheets/sheet1.xml'], mailto_32768
      refute_includes parts2['xl/worksheets/sheet1.xml'], '<hyperlinks>'
      assert_nil parts2['xl/worksheets/_rels/sheet1.xml.rels']

      # 3. At 65,529 links, a 2,079-char URL with a space exceeds 2,079 after escaping -> plain text,
      #    leaving capacity for the next valid URL as link #65,530
      p3 = File.join(dir, 'escaped_url_cap.xlsx')
      wb3 = FastExcel.open(p3, constant_memory: true, compression_level: 1)
      ws3 = wb3.add_worksheet('EscCap')
      ten_urls = Array.new(10) { |i| "https://cntral.me/e/#{i}" }
      6_552.times { ws3.append_row(ten_urls) }
      ws3.append_row(ten_urls[0, 9]) # 65,529 links
      space_2079 = 'https://example.com/a ' + ('x' * (2_079 - 'https://example.com/a '.length))
      assert_equal 2_079, space_2079.length
      ws3.append_row([space_2079])
      assert_equal 65_529, Libxlsxwriter.worksheet_get_hlink_count(ws3)
      ws3.append_row(['https://cntral.me/e/valid_65530'])
      assert_equal 65_530, Libxlsxwriter.worksheet_get_hlink_count(ws3)
      assert_equal :no_error, wb3.close
      parts3 = read_zip_parts(p3)
      assert_includes parts3['xl/worksheets/_rels/sheet1.xml.rels'], 'https://cntral.me/e/valid_65530'
      refute_includes parts3['xl/worksheets/_rels/sheet1.xml.rels'], 'example.com/a'
    end
  end

  def test_extended_worksheet_preserves_cell_hooks_and_fast_url_in_text_columns
    hook_mod = Module.new do
      def write_value(row, col, val, fmt = nil)
        (@hook_log ||= []) << [:value, row, col, val]
        super
      end

      def write_string(row, col, str, fmt)
        (@hook_log ||= []) << [:string, row, col, str] unless @in_wv
        super
      end
    end

    url_subclass = Class.new(FastExcel::URL) do
      def to_s
        url
      end
    end

    Dir.mktmpdir do |dir|
      p_hooked = File.join(dir, 'hooked.xlsx')
      p_plain  = File.join(dir, 'plain.xlsx')

      wb_h = FastExcel.open(p_hooked, constant_memory: true, compression_level: 1)
      ws_h = wb_h.add_worksheet('Sheet1')
      ws_h.extend(hook_mod)
      ws_h.text_columns = [0, 2]
      ws_h.append_row(['Tag', 'Mass', 'Notes'])
      ws_h.append_row(['00142', 12.5, url_subclass.new('https://cntr.al/to_dos/1')])
      ws_h.append_row(['50%', 0.0, 'https://example.com/literal'])

      # Failed row must raise atomically BEFORE invoking any cell hook
      log_before = ws_h.instance_variable_get(:@hook_log).size
      assert_raises(RuntimeError) { ws_h.append_row(['BAD', Float::NAN, 'nope']) }
      assert_equal log_before, ws_h.instance_variable_get(:@hook_log).size

      assert_equal 0, ws_h.fast_rows_written
      assert_equal :no_error, wb_h.close

      # Unextended sibling workbook still takes the native fast path
      wb_p = FastExcel.open(p_plain, constant_memory: true, compression_level: 1)
      ws_p = wb_p.add_worksheet('Sheet1')
      ws_p.text_columns = [0, 2]
      ws_p.append_row(['Tag', 'Mass', 'Notes'])
      ws_p.append_row(['00142', 12.5, url_subclass.new('https://cntr.al/to_dos/1')])
      ws_p.append_row(['50%', 0.0, 'https://example.com/literal'])
      assert_equal 2, ws_p.fast_rows_written # row 0 and row 2 hit fast path; row 1 has FastExcel::URL
      assert_equal :no_error, wb_p.close

      # Hooked and unhooked workbooks produce byte-identical worksheet XML & rels
      parts_h = read_zip_parts(p_hooked)
      parts_p = read_zip_parts(p_plain)
      assert_equal parts_p['xl/worksheets/sheet1.xml'], parts_h['xl/worksheets/sheet1.xml']
      assert_equal parts_p['xl/worksheets/_rels/sheet1.xml.rels'], parts_h['xl/worksheets/_rels/sheet1.xml.rels']
      assert_includes parts_p['xl/worksheets/_rels/sheet1.xml.rels'], 'https://cntr.al/to_dos/1'
      refute_includes parts_p['xl/worksheets/_rels/sheet1.xml.rels'], 'https://example.com/literal'

      # Hook log captured exact header + 2 data rows with preserved subclass #to_s
      log = ws_h.instance_variable_get(:@hook_log)
      assert_equal 'https://cntr.al/to_dos/1', log.find { |k, r, c, _| k == :value && r == 1 && c == 2 }[3].to_s
      assert_equal '00142', log.find { |k, r, c, _| k == :string && r == 1 && c == 0 }[3]
      assert_equal '50%', log.find { |k, r, c, _| k == :string && r == 2 && c == 0 }[3]

      # Edge cases (M3, L1, L2): unrelated/failed extend, singleton hook, custom-init URL subclass, lazy Money#format
      p_edge = File.join(dir, 'edge.xlsx')
      wb_e = FastExcel.open(p_edge, constant_memory: true, compression_level: 1)

      ws_unrelated = wb_e.add_worksheet('Unrelated')
      ws_unrelated.extend(Module.new { def helper_only; :ok; end })
      assert_raises(TypeError) { ws_unrelated.extend(123) }
      ws_unrelated.append_row(['A', 1])
      assert_equal 1, ws_unrelated.fast_rows_written

      singleton_hits = []
      ws_singleton = wb_e.add_worksheet('SingletonHook')
      ws_singleton.define_singleton_method(:write_value) do |row_num, col_num, val, fmt = nil|
        singleton_hits << [row_num, col_num, val]
        super(row_num, col_num, val, fmt)
      end
      ws_singleton.append_row(['Tag', 42])
      assert_equal 0, ws_singleton.fast_rows_written
      assert_equal [[0, 0, 'Tag'], [0, 1, 42]], singleton_hits

      prefix_url_cls = Class.new(FastExcel::URL) do
        def initialize(path)
          super("https://prefixed.test/#{path}")
        end
      end
      ws_url = wb_e.add_worksheet('PrefixedUrl')
      ws_url.text_columns = [0]
      ws_url.append_row([prefix_url_cls.new('doc/1'), Date.new(2026, 9, 1)])

      assert_equal :no_error, wb_e.close
      parts_e = read_zip_parts(p_edge)
      assert_includes parts_e['xl/worksheets/_rels/sheet3.xml.rels'], 'Target="https://prefixed.test/doc/1"'
      refute_includes parts_e['xl/worksheets/_rels/sheet3.xml.rels'], 'https://prefixed.test/https://prefixed.test/'
    end
  end

  def test_streaming_writer_available_tracks_attached_native_symbols
    assert FastExcel.streaming_writer_available?
    FastExcel::STREAMING_WRITER_NATIVE_FUNCTIONS.each do |fn|
      assert Libxlsxwriter.native_function_attached?(fn), "expected #{fn} attached"
    end
    refute Libxlsxwriter.native_function_attached?(:nonexistent_native_symbol_xyz)

    # Simulate mismatched native library missing worksheet_write_scaled_decimal_row
    attached_map = Libxlsxwriter.instance_variable_get(:@attached_native_functions)
    orig = attached_map[:worksheet_write_scaled_decimal_row]
    begin
      attached_map[:worksheet_write_scaled_decimal_row] = false
      refute FastExcel.streaming_writer_available?
      Dir.mktmpdir do |dir|
        p = File.join(dir, 'fallback.xlsx')
        wb = FastExcel.open(p, constant_memory: true)
        ws = wb.add_worksheet('Sheet1')
        ws.append_row(['Tag', 42])
        assert_equal 0, ws.fast_rows_written, "must fall back to Ruby per-cell writes when native symbols are missing"
        assert_equal :no_error, wb.close
      end
    ensure
      attached_map[:worksheet_write_scaled_decimal_row] = orig
    end
    assert FastExcel.streaming_writer_available?
  end

  def test_open_rejects_unattached_workbook_new_opt_before_creating_tmpdir
    attached_map = Libxlsxwriter.instance_variable_get(:@attached_native_functions)
    orig = attached_map[:workbook_new_opt]
    mktmpdir_called = false
    Dir.singleton_class.alias_method :__orig_mktmpdir_for_test, :mktmpdir
    Dir.define_singleton_method(:mktmpdir) { |*a, **kw, &b| mktmpdir_called = true; __orig_mktmpdir_for_test(*a, **kw, &b) }
    begin
      attached_map[:workbook_new_opt] = false
      assert_raises(FFI::NotFoundError) { FastExcel.open(nil, constant_memory: true) }
      refute mktmpdir_called, "FastExcel.open must not allocate a temp dir when workbook_new_opt is unattached"
    ensure
      attached_map[:workbook_new_opt] = orig
      Dir.singleton_class.alias_method :mktmpdir, :__orig_mktmpdir_for_test
      Dir.singleton_class.remove_method :__orig_mktmpdir_for_test
    end
  end
end
