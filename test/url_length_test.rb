require_relative 'test_helper'
require 'tmpdir'
require 'zip'

describe "FastExcel::WorksheetExt.url_fits?" do

  before do
    @workbook = FastExcel.open(constant_memory: false)
    @worksheet = @workbook.add_worksheet
    @row = 0
  end

  # Whether worksheet_write_url_opt() takes the URL as a link rather than refusing it as too long, printing the
  # refusal to stderr from C. Each URL gets a row of its own.
  def c_takes?(url)
    result = nil
    capture_subprocess_io { result = @worksheet.write_url(@row, 0, url, nil) }
    @row += 1
    assert_includes([:no_error, :error_worksheet_max_url_length_exceeded], result)
    result == :no_error
  end

  def assert_measured_as_c_measures(expected, url)
    assert_equal(expected, FastExcel::WorksheetExt.url_fits?(url), "url_fits? on #{url.bytesize} bytes")
    assert_equal(expected, c_takes?(url), "worksheet_write_url_opt() on #{url.bytesize} bytes")
  end

  it "should count each character that escapes as three, before the first # only" do
    assert_measured_as_c_measures(true,  "https://example.test/" + " " * 686) # 21 + 686 * 3 = 2,079 once escaped.
    assert_measured_as_c_measures(false, "https://example.test/" + " " * 687)
    assert_measured_as_c_measures(true,  "https://example.test/" + "\"<>[]`^{}" * 76 + "a" * 6) # 21 + 76 * 9 * 3 + 6.
    assert_measured_as_c_measures(false, "https://example.test/" + "\"<>[]`^{}" * 76 + "a" * 7)
    assert_measured_as_c_measures(true,  "https://example.test/a#" + " " * 2_056) # A fragment is not escaped.
    assert_measured_as_c_measures(false, "https://example.test/a#" + " " * 2_057) # But it counts towards the whole URL.
  end

  it "should count a % as three unless two hex digits follow it" do
    assert_measured_as_c_measures(true,  "https://example.test/" + "a" * 2_055 + "%41")
    assert_measured_as_c_measures(false, "https://example.test/" + "a" * 2_056 + "%4")
    assert_measured_as_c_measures(false, "https://example.test/" + "a" * 2_057 + "%")
    assert_measured_as_c_measures(false, "https://example.test/" + "a" * 2_055 + "%zz")
    assert_measured_as_c_measures(true,  "https://example.test/" + "a" * 2_054 + "%4#")
    assert_measured_as_c_measures(false, "https://example.test/" + "a" * 2_055 + "%4#") # The # ends what is escaped.
  end

  it "should count the whole URL in characters, not bytes" do
    assert_measured_as_c_measures(true,  "https://example.test/" + "é" * 1_000 + "#" + "é" * 1_000 + "a" * 57) # 2,079 characters, 4,079 bytes.
    assert_measured_as_c_measures(false, "https://example.test/" + "é" * 1_000 + "#" + "é" * 1_000 + "a" * 58)
    assert_measured_as_c_measures(true,  ("https://example.test/" + "é" * 2_058).encode("ISO-8859-1")) # One byte each.
  end

  # Whether the workbook gets the link whole: C takes the URL, and each attribute it writes for the link, cut to 2,079
  # bytes if longer, reads back from the closed file as it went in. These URLs have nothing for C or XML to escape.
  def assert_written_whole(expected, url)
    assert_equal(expected, FastExcel::WorksheetExt.url_fits?(url), "url_fits? on #{url.bytesize} bytes")

    internal = url.start_with?("internal:")
    rest = internal ? url.byteslice(9..-1) : url
    target, hash, fragment = rest.partition("#")
    sent = internal ? [target, hash.empty? ? rest : fragment] : [target, hash.empty? ? nil : fragment]

    Dir.mktmpdir do |dir|
      path = File.join(dir, "link.xlsx")
      workbook = FastExcel.open(path, constant_memory: false)
      assert_equal(:no_error, workbook.add_worksheet("Sheet1").write_url(0, 0, url, nil)) # C takes each of these, whole or not.
      workbook.close

      Zip::File.open(path) do |zip|
        link = zip.read("xl/worksheets/sheet1.xml").b[/<hyperlink [^>]*>/n]
        location = link[/ location="([^"]*)"/n, 1]
        written = if internal
                    [location, link[/ display="([^"]*)"/n, 1]]
                  else
                    [zip.read("xl/worksheets/_rels/sheet1.xml.rels").b[/ Target="([^"]*)"/n, 1], location]
                  end
        assert_equal(expected, written == sent.map { |part| part&.b }, "written whole, #{written.map { |part| part&.bytesize }} of #{sent.map { |part| part&.bytesize }} bytes")
      end
    end
  end

  it "should hold what C writes of a link to 2,079 bytes, which a URL of fewer characters passes when it is not all ASCII" do
    assert_written_whole(true,  "https://example.test/" + "é" * 1_029)         # 2,079 bytes.
    assert_written_whole(false, "https://example.test/" + "é" * 1_030)         # 1,051 characters, 2,081 bytes: cut.
    assert_written_whole(true,  "https://example.test/" + "😀" * 514 + "ab")   # 21 + 2,056 + 2.
    assert_written_whole(false, "https://example.test/" + "😀" * 515)          # Cut inside a character, which leaves the XML invalid.
    assert_written_whole(true,  "https://example.test/#" + "é" * 1_039 + "a")  # A location of 2,079 bytes.
    assert_written_whole(false, "https://example.test/#" + "é" * 1_040)
    assert_written_whole(true,  "internal:'Sheet1'!A1#" + "é" * 1_039 + "a")   # An internal link's display text.
    assert_written_whole(false, "internal:'Sheet1'!A1#" + "é" * 1_040)
  end

  it "should measure internal and external links as C does" do
    assert_measured_as_c_measures(true,  "internal:" + " " * 2_070) # Not escaped, where a URL's 2,070 spaces would be 6,210 characters.
    assert_measured_as_c_measures(true,  "external:c:/" + " " * 10 + "a" * 2_038) # "file:///c:\%20%20…aaa": 2,079.
    assert_measured_as_c_measures(false, "external:c:/" + " " * 10 + "a" * 2_039)
    assert_measured_as_c_measures(true,  "external:./" + " " * 10 + "a" * 2_049) # "%20%20…aaa", without its ".\": 2,079.
    assert_measured_as_c_measures(false, "external:./" + " " * 10 + "a" * 2_050)
    assert_measured_as_c_measures(true,  "https://example.test/external:" + " " * 10 + "a" * 2_020) # Anywhere: 9 bytes fewer and a "file:///" to C, 2,080 as a URL.
    assert_measured_as_c_measures(false, "https://example.test/external:" + " " * 10 + "a" * 2_021)
  end

  it "should hold an internal or external link to 2,079 characters in all, as write_value always did, though C would take more" do
    ["internal:" + "a" * 2_071, "external:./" + "a" * 2_069, "https://example.test/?q=external:" + "a" * 2_047].each do |url| # 2,080 each.
      assert_equal(false, FastExcel::WorksheetExt.url_fits?(url))
      assert_equal(true, c_takes?(url))
    end
  end

  it "should stop at the first NUL byte, where C stops reading" do
    assert_measured_as_c_measures(true, ("https://example.test/" + " " * 700).encode("UTF-16LE")) # "h" to C.
  end

  it "should fit any URL of 693 bytes or fewer" do
    assert_measured_as_c_measures(true, " " * 693)
    assert_measured_as_c_measures(false, " " * 694)
  end

  it "should write as text, printing nothing to stderr, a URL that only its escaping makes too long" do
    url = "https://example.test/" + " " * 700

    out, err = capture_subprocess_io do
      @worksheet.write_value(0, 0, url)
      @worksheet.write_value(1, 0, FastExcel::URL.new(url))
    end

    assert_equal("", out)
    assert_equal("", err)
    assert_equal(0, Libxlsxwriter.worksheet_get_hlink_count(@worksheet))
    @workbook.close
    sheet = parse_xlsx(@workbook.filename).sheet(0)
    assert_equal([url, :string], [sheet.cell(1, 1), sheet.celltype(1, 1)])
    assert_equal([url, :string], [sheet.cell(2, 1), sheet.celltype(2, 1)])
  end

  it "should keep as a link a URL that fits once escaped" do
    @worksheet.write_value(0, 0, "https://example.test/" + " " * 686)
    @worksheet.write_value(1, 0, FastExcel::URL.new("https://example.test/" + " " * 686))

    assert_equal(2, Libxlsxwriter.worksheet_get_hlink_count(@worksheet))
  end

end
