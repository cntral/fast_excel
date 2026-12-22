require_relative './fast_excel/binding'
require 'set'
require 'date' # `write_value` converts Time values with `Time#to_datetime`, which the date library defines.

# not used for now
#require_relative '../ext/fast_excel/text_width_ext'

module FastExcel

  class Formula
    attr_accessor :fml
    def initialize(fml)
      @fml = fml
    end
  end

  class URL
    attr_accessor :url
    def initialize(url)
      @url = url
    end

    def to_s
      @url.to_s
    end
  end

  DEF_COL_WIDTH = 8.43

  STREAMING_WRITER_NATIVE_FUNCTIONS = %i[
    workbook_new_opt
    workbook_set_compression_level
    worksheet_write_row_fast
    worksheet_write_scaled_decimal_row
    worksheet_get_hlink_count
  ].freeze

  def self.streaming_writer_available?
    STREAMING_WRITER_NATIVE_FUNCTIONS.all? { |fn| Libxlsxwriter.native_function_attached?(fn) }
  end

  def self.open(filename = nil, constant_memory: false, default_format: nil, use_zip64: false, compression_level: nil)
    if default_format && !default_format.is_a?(Hash)
      raise "default_format argument must be a hash"
    end
    if !compression_level.nil? && !compression_level.is_a?(Integer)
      raise TypeError, "no implicit conversion of #{compression_level.class} into Integer"
    end
    unless Libxlsxwriter.native_function_attached?(:workbook_new_opt)
      raise FFI::NotFoundError.new("workbook_new_opt", Libxlsxwriter.ffi_libraries.map(&:name))
    end

    tmp_file = false
    if filename
      if File.exist?(filename) && File.size(filename) > 0
        raise ArgumentError, "File '#{filename}' already exists. FastExcel can not open existing files, only create new files"
      end
    else
      require 'tmpdir'
      filename = "#{Dir.mktmpdir}/fast_excel.xlsx"
      tmp_file = true
    end

    filename = filename.to_s if defined?(Pathname) && filename.is_a?(Pathname)

    opt = Libxlsxwriter::WorkbookOptions.new
    opt[:constant_memory] = constant_memory ? 1 : 0
    opt[:use_zip64] = use_zip64 ? 1 : 0
    workbook = Libxlsxwriter.workbook_new_opt(filename, opt)

    result = Libxlsxwriter::Workbook.new(workbook)
    result.tmp_file = tmp_file
    result.filename = filename
    result.send(:arm_finalizer!)

    begin
      Libxlsxwriter.workbook_set_compression_level(result, compression_level) unless compression_level.nil?
      result.default_format.set(default_format) if default_format
    rescue Exception
      result.dispose
      raise
    end

    result
  end

  # Creates internal Libxlsxwriter::Datetime from Datetime object
  def self.lxw_datetime(time)
    date = Libxlsxwriter::Datetime.new
    date[:year] = time.year
    date[:month] = time.month
    date[:day] = time.day
    date[:hour] = time.hour
    date[:min] = time.minute
    date[:sec] = time.second
    date
  end

  # Creates internal Libxlsxwriter::Datetime from Time object
  def self.lxw_time(time)
    date = Libxlsxwriter::Datetime.new
    date[:year] = time.year
    date[:month] = time.month
    date[:day] = time.day
    date[:hour] = time.hour
    date[:min] = time.min
    date[:sec] = time.sec
    date
  end

  # seconds in 1 day
  XLSX_DATE_DAY = 86400.0

  # days between 1970-jan-01 and 1900-jan-01
  XLSX_DATE_EPOCH_DIFF = 25569

  # Convert time to number of days, and change beginning point from 1st jan 1970 to 1st jan 1900
  # Offset argument should be number of seconds, if not specified then it will use Time.zone.utc_offset || 0
  #
  # https://support.microsoft.com/en-us/help/214330/differences-between-the-1900-and-the-1904-date-system-in-excel
  def self.date_num(time, offset = nil)
    unless offset
      # Try use value utc_offset
      if time.respond_to?(:utc_offset)
        offset = time.utc_offset
      # Else try use Rails' app timezone
      elsif Time.respond_to?(:zone) && !Time.zone.nil?
        offset = Time.zone.utc_offset
      else
        offset = 0 # rollback to UTC
      end
    end

    time.to_f / XLSX_DATE_DAY + XLSX_DATE_EPOCH_DIFF + offset / XLSX_DATE_DAY
  end

  def self.print_ffi_obj(value, do_print: true, offset: "", deep: false)
    result = "#{value.class}"

    value.members.each do |key|
      fval = value[key]
      field_val = if fval.is_a?(FFI::Pointer) && fval.null? || fval.nil?
        "nil"
      elsif fval.is_a?(FFI::StructLayout::CharArray)
        fval.to_str.inspect
      elsif fval.is_a?(String)
        fval.inspect
      elsif fval.is_a?(Symbol)
        fval.inspect
      elsif fval.is_a?(FFI::Struct) && deep
        print_ffi_obj(fval, do_print: false, offset: offset + "    ", deep: deep)
      else
        fval
      end

      result += "\n#{offset}* #{key}: #{field_val}"
    end

    if do_print
      puts result
    else
      return result
    end
  end


  ERROR_ENUM = Libxlsxwriter.enum_type(:error)
  COLOR_ENUM = Libxlsxwriter.enum_type(:defined_colors)
  EXTRA_COLORS = {
    alice_blue: 0xF0F8FF,
    antique_white: 0xFAEBD7,
    aqua: 0x00FFFF,
    aquamarine: 0x7FFFD4,
    azure: 0xF0FFFF,
    beige: 0xF5F5DC,
    bisque: 0xFFE4C4,
    black: 0x000000,
    blanched_almond: 0xFFEBCD,
    blue: 0x0000FF,
    blue_violet: 0x8A2BE2,
    brown: 0xA52A2A,
    burly_wood: 0xDEB887,
    cadet_blue: 0x5F9EA0,
    chartreuse: 0x7FFF00,
    chocolate: 0xD2691E,
    coral: 0xFF7F50,
    cornflower_blue: 0x6495ED,
    cornsilk: 0xFFF8DC,
    crimson: 0xDC143C,
    cyan: 0x00FFFF,
    dark_blue: 0x00008B,
    dark_cyan: 0x008B8B,
    dark_golden_rod: 0xB8860B,
    dark_gray: 0xA9A9A9,
    dark_grey: 0xA9A9A9,
    dark_green: 0x006400,
    dark_khaki: 0xBDB76B,
    dark_magenta: 0x8B008B,
    dark_olive_green: 0x556B2F,
    dark_orange: 0xFF8C00,
    dark_orchid: 0x9932CC,
    dark_red: 0x8B0000,
    dark_salmon: 0xE9967A,
    dark_sea_green: 0x8FBC8F,
    dark_slate_blue: 0x483D8B,
    dark_slate_gray: 0x2F4F4F,
    dark_slate_grey: 0x2F4F4F,
    dark_turquoise: 0x00CED1,
    dark_violet: 0x9400D3,
    deep_pink: 0xFF1493,
    deep_sky_blue: 0x00BFFF,
    dim_gray: 0x696969,
    dim_grey: 0x696969,
    dodger_blue: 0x1E90FF,
    fire_brick: 0xB22222,
    floral_white: 0xFFFAF0,
    forest_green: 0x228B22,
    fuchsia: 0xFF00FF,
    gainsboro: 0xDCDCDC,
    ghost_white: 0xF8F8FF,
    gold: 0xFFD700,
    golden_rod: 0xDAA520,
    gray: 0x808080,
    grey: 0x808080,
    green: 0x008000,
    green_yellow: 0xADFF2F,
    honey_dew: 0xF0FFF0,
    hot_pink: 0xFF69B4,
    indian_red: 0xCD5C5C,
    indigo: 0x4B0082,
    ivory: 0xFFFFF0,
    khaki: 0xF0E68C,
    lavender: 0xE6E6FA,
    lavender_blush: 0xFFF0F5,
    lawn_green: 0x7CFC00,
    lemon_chiffon: 0xFFFACD,
    light_blue: 0xADD8E6,
    light_coral: 0xF08080,
    light_cyan: 0xE0FFFF,
    light_golden_rod_yellow: 0xFAFAD2,
    light_gray: 0xD3D3D3,
    light_grey: 0xD3D3D3,
    light_green: 0x90EE90,
    light_pink: 0xFFB6C1,
    light_salmon: 0xFFA07A,
    light_sea_green: 0x20B2AA,
    light_sky_blue: 0x87CEFA,
    light_slate_gray: 0x778899,
    light_slate_grey: 0x778899,
    light_steel_blue: 0xB0C4DE,
    light_yellow: 0xFFFFE0,
    lime: 0x00FF00,
    lime_green: 0x32CD32,
    linen: 0xFAF0E6,
    magenta: 0xFF00FF,
    maroon: 0x800000,
    medium_aqua_marine: 0x66CDAA,
    medium_blue: 0x0000CD,
    medium_orchid: 0xBA55D3,
    medium_purple: 0x9370DB,
    medium_sea_green: 0x3CB371,
    medium_slate_blue: 0x7B68EE,
    medium_spring_green: 0x00FA9A,
    medium_turquoise: 0x48D1CC,
    medium_violet_red: 0xC71585,
    midnight_blue: 0x191970,
    mint_cream: 0xF5FFFA,
    misty_rose: 0xFFE4E1,
    moccasin: 0xFFE4B5,
    navajo_white: 0xFFDEAD,
    navy: 0x000080,
    old_lace: 0xFDF5E6,
    olive: 0x808000,
    olive_drab: 0x6B8E23,
    orange: 0xFFA500,
    orange_red: 0xFF4500,
    orchid: 0xDA70D6,
    pale_golden_rod: 0xEEE8AA,
    pale_green: 0x98FB98,
    pale_turquoise: 0xAFEEEE,
    pale_violet_red: 0xDB7093,
    papaya_whip: 0xFFEFD5,
    peach_puff: 0xFFDAB9,
    peru: 0xCD853F,
    pink: 0xFFC0CB,
    plum: 0xDDA0DD,
    powder_blue: 0xB0E0E6,
    purple: 0x800080,
    rebecca_purple: 0x663399,
    red: 0xFF0000,
    rosy_brown: 0xBC8F8F,
    royal_blue: 0x4169E1,
    saddle_brown: 0x8B4513,
    salmon: 0xFA8072,
    sandy_brown: 0xF4A460,
    sea_green: 0x2E8B57,
    sea_shell: 0xFFF5EE,
    sienna: 0xA0522D,
    silver: 0xC0C0C0,
    sky_blue: 0x87CEEB,
    slate_blue: 0x6A5ACD,
    slate_gray: 0x708090,
    slate_grey: 0x708090,
    snow: 0xFFFAFA,
    spring_green: 0x00FF7F,
    steel_blue: 0x4682B4,
    tan: 0xD2B48C,
    teal: 0x008080,
    thistle: 0xD8BFD8,
    tomato: 0xFF6347,
    turquoise: 0x40E0D0,
    violet: 0xEE82EE,
    wheat: 0xF5DEB3,
    white: 0xFFFFFF,
    white_smoke: 0xF5F5F5,
    yellow: 0xFFFF00,
    yellow_green: 0x9ACD32
  }.freeze

  # Convert hex string, color name or hex number to color hex number
  def self.color_to_hex(value)
    orig_value = value
    value = value.to_s if value.is_a?(Symbol)

    if value.is_a?(String)
      if EXTRA_COLORS[value.to_sym]
        return EXTRA_COLORS[value.to_sym]
      elsif COLOR_ENUM.find(value.to_sym)
        return COLOR_ENUM.find(value.to_sym)
      elsif COLOR_ENUM.find("color_#{value.to_sym}")
        return COLOR_ENUM.find("color_#{value.to_sym}")
      elsif value =~ /^#?(0x)?([\da-f]){6}$/i
        value = value.sub('#', '') if value.start_with?('#')
        return value.start_with?('0x') ? value.to_i(16) : "0x#{value}".to_i(16)
      else
        raise ArgumentError, "Unknown color value #{orig_value.inspect}, expected hex string or color name"
      end
    end

    return value if value.is_a?(Numeric)

    raise ArgumentError, "Can not use #{value.class} (#{value.inspect}) for color value, expected String or Hex Number"
  end

  module AttributeHelper
    def set(values)
      values.each do |key, value|
        if respond_to?("#{key}=")
          send("#{key}=", value)
        elsif respond_to?("set_#{key}=")
          send("set_#{key}=", value)
        else
          self[key] = value
        end
      end

      self
    end

    def fields_hash
      res = {}
      members.each do |key|
        #p [key, self[key]]
        res[key] = respond_to?(key) ? send(key) : self[key]
      end
      res
    end

    def pretty_print(pp)
      pp fields_hash
    end
  end

  module WorkbookExt
    include AttributeHelper
    attr_accessor :tmp_file, :is_open, :filename
    attr_reader :close_error

    def self.make_finalizer(raw_ptr, released, tmp_info)
      proc do
        unless released[0]
          released[0] = true
          Libxlsxwriter.workbook_free_raw(raw_ptr) if raw_ptr && !raw_ptr.null?
          if tmp_info[0] && tmp_info[1] == Process.pid
            dir = File.dirname(tmp_info[0])
            FileUtils.remove_entry(dir) if File.exist?(dir)
          end
        end
      end
    end

    def initialize(struct)
      @is_open = true
      @disposed = false
      @close_error = nil
      @sheet_names = Set.new
      @sheets = []
      @native_released = [false]
      @finalizer_tmp_info = [nil, Process.pid]
      @finalizer_armed = false
      super(struct)
    end

    def arm_finalizer!
      @finalizer_tmp_info[0] = tmp_file ? filename : nil
      return if @finalizer_armed

      @finalizer_armed = true
      ObjectSpace.define_finalizer(
        self,
        WorkbookExt.make_finalizer(to_ptr, @native_released, @finalizer_tmp_info)
      )
    end
    private :arm_finalizer!

    def add_format(options = nil)
      new_format = super()
      new_format.set(options) if options
      new_format
    end

    def bold_cell_format
      bold = add_format
      bold.set_bold
      bold
    end

    alias_method :bold_format, :bold_cell_format

    # "#,##0.00"
    # "[$-409]m/d/yy h:mm AM/PM;@"
    def number_format(pattern)
      format = add_format
      format.set_num_format(pattern)
      format
    end

    def add_worksheet(sheetname = nil)
      if !sheetname.nil?
        error = validate_worksheet_name(sheetname)
        if error != :no_error
          error_code = ERROR_ENUM.find(error)
          error_str = error_code ? Libxlsxwriter.strerror(error_code) : ''
          raise ArgumentError, "Invalid worksheet name '#{sheetname}': (#{error_code} - #{error}) #{error_str}"
        end
      end

      sheet = super(sheetname)
      sheet.workbook = self
      @sheets << sheet
      @sheet_names << sheet[:name]
      sheet
    end

    def get_worksheet_by_name(name)
      sheet = super(name)
      sheet.workbook = self

      sheet
    end

    def close
      return (@close_error || :no_error) unless @is_open
      @is_open = false
      @sheets.each(&:close)
      @native_released[0] = true
      @close_error = super
    end

    def dispose
      return nil unless @is_open
      @is_open = false
      @disposed = true
      @sheets.each(&:close)
      unless @native_released[0]
        @native_released[0] = true
        Libxlsxwriter.workbook_free_raw(to_ptr) unless to_ptr.null?
      end
      remove_tmp_folder
      nil
    end

    def free
      dispose
    end

    def read_string
      raise "FastExcel workbook was disposed" if @disposed
      close if @is_open
      unless @close_error == :no_error
        raise "FastExcel could not write #{filename}: #{Libxlsxwriter.strerror(@close_error)}"
      end
      File.open(filename, 'rb', &:read)
    ensure
      remove_tmp_folder
    end

    def remove_tmp_folder
      return unless tmp_file && filename
      return unless @finalizer_tmp_info[1] == Process.pid
      dir = File.dirname(filename)
      FileUtils.remove_entry(dir) if File.exist?(dir)
    end

    def constant_memory?
      #FastExcel.print_ffi_obj(self[:options])
      @constant_memory ||= self[:options][:constant_memory] != 0
    end
  end

  module WorksheetExt
    PERCENT_REGEX = /\A(\d|\.)*%\z/
    TIME_24H_REGEX = /\A(?:[01]\d|2[0123]):(?:[012345]\d):(?:[012345]\d)\z/
    MAX_FAST_URL_BYTES = 2079
    MAX_WORKSHEET_URLS = 65_530
    URL_ESCAPED_CHARACTERS = " \"<>[]`^{}".freeze  # A space and the rest, which lxw_escape_url_characters() writes as %XX, as it does a % that starts no escape.
    UTF8_CONTINUATION_BYTES = "\x80-\xBF".b.freeze # In String#count's notation: the bytes lxw_utf8_strlen() does not count.

    # Whether worksheet_write_url_opt() takes a URL as a link, and the workbook gets that link whole. C refuses a URL
    # longer than Excel's 2,079 characters with :error_worksheet_max_url_length_exceeded and prints it to stderr, from
    # C, where Ruby can not catch it. And it writes each part of a link it takes into an XML attribute that holds 2,079
    # bytes, cutting a longer one short, in the middle of a character if need be, which leaves the file's XML invalid.
    # write_value writes a URL that does not fit as text, without handing it to C.
    #
    # C counts every byte but a UTF-8 continuation byte, which in UTF-8 is a character, and reads a String up to its
    # first NUL byte, as here. It holds two lengths to 2,079 characters: the whole URL, and the part before its first
    # "#" once escaped, where a space, each of "<>[]`^{} and each % not followed by two hex digits become %XX. So a URL
    # well under 2,079 characters can be too long: "https://example.test/" and 700 spaces. That escaped part is the
    # link's target, and what follows the "#" its location, each written whole only at 2,079 bytes or fewer: so a URL
    # of 2,079 characters that is not all ASCII can be too long as well.
    #
    # C reads "internal:" or "external:" anywhere in a URL as a link inside the workbook or to a file, and takes the
    # link from the URL's 10th byte on. An internal link's target is not escaped, and is written as its location; what
    # follows its "#" is its display text. An external link's target is escaped, with the "file:///" C puts in front of
    # a path with a ":" or two slashes in a row, either way round, or less the "./" or ".\" it drops from the front of
    # one with neither. Those are measured as C measures them, and held to 2,079 characters in all as well, as
    # write_value always held them, although C does not hold them to it.
    def self.url_fits?(url, max_length = MAX_FAST_URL_BYTES)
      bytes = url.to_s.b
      return true if bytes.bytesize <= max_length / 3 # Fits even with every byte escaped, or 9 bytes fewer and a "file:///".

      bytes = bytes.byteslice(0, bytes.index("\0")) if bytes.include?("\0") # Where C stops reading, as in a UTF-16 String.
      return false if bytes.bytesize - bytes.count(UTF8_CONTINUATION_BYTES) > max_length

      kind = if bytes.include?("external:") then :external
             elsif bytes.include?("internal:") then :internal
             else :url
             end
      target, _, fragment = (kind == :url ? bytes : bytes.byteslice(9..-1)).partition("#")
      return false if fragment.bytesize > max_length # Written as an XML attribute: a location, or an internal link's display text.

      length = target.bytesize # In bytes, as it is written, which is never fewer than the characters C holds to the limit.
      unless kind == :internal
        loose_percents = target.count("%")
        loose_percents -= target.scan(/%[0-9A-Fa-f]{2}/).size if loose_percents > 0 # No %XX holds another %, so none overlap.
        length += 2 * (target.count(URL_ESCAPED_CHARACTERS) + loose_percents)
      end
      if kind == :external
        path = target.tr("/", "\\")
        if path.include?(":") || path.include?("\\\\")
          length += "file:///".length
        elsif path.start_with?(".\\")
          length -= 2
        end
      end

      length <= max_length
    end

    attr_accessor :workbook
    attr_reader :fast_rows_written

    include AttributeHelper

    def initialize(struct)
      @is_open = true
      @col_formats = {}
      @last_row_number = -1
      @url_counter = 0
      @fast_rows_written = 0
      @text_column_flags = nil
      super(struct)
    end

    def text_columns=(columns)
      if columns.nil? || columns.empty?
        @text_column_flags = nil
      else
        flags = []
        columns.each { |col| flags[col] = true if col.is_a?(Integer) && col >= 0 && col < 16_384 }
        @text_column_flags = flags.empty? ? nil : flags
      end
    end

    CELL_WRITE_HOOK_METHODS = %i[
      write_value write_string write_number write_datetime write_boolean
      write_url write_url_opt write_blank write_formula
    ].freeze
    private_constant :CELL_WRITE_HOOK_METHODS

    def extend(*modules)
      res = super
      @cell_hooks_extended = true if modules.any? { |mod| (mod.instance_methods & CELL_WRITE_HOOK_METHODS).any? }
      res
    end

    def singleton_method_added(name)
      @cell_hooks_extended = true if CELL_WRITE_HOOK_METHODS.include?(name)
      super
    end

    def write_row(row_number, values, formats = nil)
      if workbook.constant_memory? && row_number < @last_row_number
        raise ArgumentError, "Can not write to saved row in constant_memory mode (attempted row: #{row_number}, last saved row: #{last_row_number})"
      end

      if workbook.constant_memory? && !auto_width? && !@cell_hooks_extended && FastExcel.streaming_writer_available? && values.is_a?(Array) && !values.empty?
        fast_res = try_write_row_fast(row_number, values, formats)
        unless fast_res.nil?
          if fast_res == :no_error
            @last_row_number = row_number if row_number > @last_row_number
            @fast_rows_written += 1
            return values
          end
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(fast_res)}"
        end
      end

      if row_number < 0 || row_number >= 1_048_576
        raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_worksheet_index_out_of_range)}"
      end
      if !formats.nil? && !formats.is_a?(Array) && !formats.is_a?(Libxlsxwriter::Format)
        raise TypeError, "Invalid format: expected Libxlsxwriter::Format, Array, or nil, got #{formats.class}"
      end

      text_flags = @text_column_flags
      orig_values = values
      if values.is_a?(Array)
        if values.size > 16_384
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_worksheet_index_out_of_range)}"
        end
        prepared = Array.new(values.size)
        prepared_formats = formats ? Array.new(values.size) : nil
        values.each_with_index do |v, idx|
          if idx >= 16_384
            raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_worksheet_index_out_of_range)}"
          end
          snap = snapshot_row_value(v, as_text: !!(text_flags && text_flags[idx]))
          fmt = validate_fallback_cell!(row_number, snap, idx, formats, text_flags)
          prepared[idx] = snap
          prepared_formats[idx] = fmt if prepared_formats
        end
      else
        prepared = []
        prepared_formats = formats ? [] : nil
        idx = 0
        values.each do |*args|
          if prepared.size >= 16_384
            raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_worksheet_index_out_of_range)}"
          end
          v = args.size <= 1 ? args[0] : args
          snap = snapshot_row_value(v, as_text: !!(text_flags && text_flags[idx]))
          fmt = validate_fallback_cell!(row_number, snap, idx, formats, text_flags)
          prepared << snap
          prepared_formats << fmt if prepared_formats
          idx += 1
        end
      end
      prepared.each_with_index do |value, index|
        format = prepared_formats ? prepared_formats[index] : nil

        if text_flags && text_flags[index] && !value.nil? && !value.is_a?(FastExcel::URL)
          err = write_string(row_number, index, value.to_s, format)
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(err)}" if err && err != :no_error && err != :error_max_string_length_exceeded
          add_text_width(value, format, index) if auto_width? && err == :no_error
          @last_row_number = row_number if row_number > @last_row_number
        else
          err = write_value(row_number, index, value, format)
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(err)}" if err && err != :no_error && err != :error_max_string_length_exceeded
        end
      end
      orig_values.is_a?(Array) ? orig_values : prepared
    end

    def write_numbers(row_number, first_cell_number, numbers, format = nil)
      if workbook.constant_memory? && row_number < @last_row_number
        raise ArgumentError, "Can not write to saved row in constant_memory mode (attempted row: #{row_number}, last saved row: #{last_row_number})"
      end
      return :error_worksheet_index_out_of_range if row_number < 0 || row_number >= 1_048_576
      return :no_error if numbers.empty?
      if row_number < 0 || row_number >= 1_048_576 || first_cell_number < 0 || first_cell_number + numbers.size > 16_384
        return :error_worksheet_index_out_of_range
      end

      @write_numbers_buffer = FFI::MemoryPointer.new(:double, numbers.size) if @write_numbers_buffer.nil? || @write_numbers_buffer.size < numbers.size * FFI.type_size(:double)
      @write_numbers_buffer.put_array_of_double(0, numbers)

      err = Libxlsxwriter.worksheet_write_numbers(self, row_number, first_cell_number, @write_numbers_buffer, numbers.size, format)
      @last_row_number = row_number if err == :no_error && row_number > @last_row_number
      err
    end

    def write_scaled_decimal_row(
      row_number,
      prefix_count, prefix_types, prefix_nums, prefix_strs, prefix_str_lens, prefix_formats,
      block_width, base_sign, base_sig, base_exp,
      active_count, block_offsets, factor_sigs, factor_exps,
      default_val, scale_num, scale_den, block_format,
      suffix_count, suffix_types, suffix_nums, suffix_strs, suffix_str_lens, suffix_formats
    )
      if workbook.constant_memory? && row_number < @last_row_number
        raise ArgumentError, "Can not write to saved row in constant_memory mode (attempted row: #{row_number}, last saved row: #{last_row_number})"
      end
      return :error_worksheet_index_out_of_range if row_number < 0 || row_number >= 1_048_576

      err = Libxlsxwriter.worksheet_write_scaled_decimal_row(
        self, row_number,
        prefix_count, prefix_types, prefix_nums, prefix_strs, prefix_str_lens, prefix_formats,
        block_width, base_sign, base_sig, base_exp,
        active_count, block_offsets, factor_sigs, factor_exps,
        default_val, scale_num, scale_den, block_format,
        suffix_count, suffix_types, suffix_nums, suffix_strs, suffix_str_lens, suffix_formats
      )
      if err == :no_error
        @last_row_number = row_number if row_number > @last_row_number
        @fast_rows_written += 1
        c_urls = Libxlsxwriter.worksheet_get_hlink_count(self)
        @url_counter = c_urls if c_urls > @url_counter
      end
      err
    end

    private

    def effective_hlink_count
      return @url_counter unless Libxlsxwriter.native_function_attached?(:worksheet_get_hlink_count)

      c_count = Libxlsxwriter.worksheet_get_hlink_count(self)
      @url_counter > c_count ? @url_counter : c_count
    end

    def validate_fallback_cell!(row_number, value, index, formats, text_flags)
      fmt = if formats
        if formats.is_a?(Array)
          f = formats[index]
          unless f.nil? || f.is_a?(Libxlsxwriter::Format)
            raise TypeError, "Invalid format at column #{index}: expected Libxlsxwriter::Format or nil, got #{f.class}"
          end
          f
        else
          formats
        end
      end

      return fmt if value.nil?

      if text_flags && text_flags[index] && !value.is_a?(FastExcel::URL)
        s = value.to_s
        validate_utf8_string!(s)
        return fmt
      end

      return fmt if value.is_a?(TrueClass) || value.is_a?(FalseClass)

      if value.is_a?(Numeric)
        unless value.to_f.finite?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_parameter_validation)}"
        end
      elsif value.is_a?(String)
        validate_utf8_string!(value)
        if value.length <= 32_767 && value.match?(PERCENT_REGEX)
          unless (value.delete_suffix("%").to_d / 100).to_f.finite?
            raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_parameter_validation)}"
          end
        end
      elsif value.is_a?(FastExcel::URL)
        u = value.url
        if u.nil?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_null_parameter_ignored)}"
        end
        raise TypeError, "FastExcel::URL url must be a String, got #{u.class}" unless u.is_a?(String)
        if u.empty?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_null_parameter_ignored)}"
        end
        validate_utf8_string!(u)
      elsif value.is_a?(FastExcel::Formula)
        f = value.fml
        if f.nil?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_null_parameter_ignored)}"
        end
        raise TypeError, "FastExcel::Formula fml must be a String, got #{f.class}" unless f.is_a?(String)
        if f.empty?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_null_parameter_ignored)}"
        end
        validate_utf8_string!(f)
        if f.length > 32_767
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_max_string_length_exceeded)}"
        end
      elsif value.is_a?(SnapshottedMoney)
        unless value.amount.finite?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_parameter_validation)}"
        end
      elsif defined?(Alchemist::NumericConversion) && value.is_a?(Alchemist::NumericConversion)
        unless value.value.to_f.finite?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_parameter_validation)}"
        end
      elsif defined?(Money) && value.is_a?(Money)
        unless value.to_d.to_f.finite?
          raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_parameter_validation)}"
        end
      elsif (defined?(Date) && value.is_a?(Date)) || value.is_a?(Time) || (defined?(DateTime) && value.is_a?(DateTime))
        nil
      else
        s = value.to_s
        validate_utf8_string!(s)
      end

      fmt
    end

    def validate_fallback_row!(row_number, values, formats, text_flags)
      if row_number < 0 || row_number >= 1_048_576 || values.size > 16_384
        raise "FastExcel write_row failed on row #{row_number}: #{Libxlsxwriter.strerror(:error_worksheet_index_out_of_range)}"
      end
      if !formats.nil? && !formats.is_a?(Array) && !formats.is_a?(Libxlsxwriter::Format)
        raise TypeError, "Invalid format: expected Libxlsxwriter::Format, Array, or nil, got #{formats.class}"
      end
      values.each_with_index { |value, index| validate_fallback_cell!(row_number, value, index, formats, text_flags) }
    end

    class SnapshottedText
      def initialize(str)
        @str = str
      end

      def to_s
        @str
      end
    end
    private_constant :SnapshottedText

    class SnapshottedMoney
      attr_reader :amount

      def initialize(amount, money = nil)
        @amount = amount
        @money = money
      end

      def to_s
        return @money.format if @money.respond_to?(:format)

        @money ? @money.to_s : format("$%.2f", @amount)
      end
    end
    private_constant :SnapshottedMoney

    def validate_utf8_string!(str)
      if !str.valid_encoding? || (str.encoding != Encoding::UTF_8 && !str.ascii_only?)
        raise ArgumentError, "invalid byte sequence in UTF-8"
      end
      raise ArgumentError, "string contains null byte" if str.include?("\0")
      if !str.ascii_only? && (str.include?("\uFFFE") || str.include?("\uFFFF"))
        raise ArgumentError, "string contains invalid XML character"
      end
    end

    def snapshot_row_value(v, as_text: false)
      if as_text && !v.nil? && !v.is_a?(FastExcel::URL)
        return v.frozen? ? v : v.dup if v.instance_of?(String)
        return SnapshottedText.new(v.to_s.dup.freeze)
      end

      case v
      when nil, true, false, Integer, Float, Symbol
        v
      when Numeric
        v.to_f
      when String
        v.frozen? ? v : v.dup
      when FastExcel::Formula
        fml = v.fml
        FastExcel::Formula.new(fml.is_a?(String) && !fml.frozen? ? fml.dup : fml)
      when FastExcel::URL
        url = v.url
        copied = url.is_a?(String) && !url.frozen? ? url.dup : url
        if v.instance_of?(FastExcel::URL)
          FastExcel::URL.new(copied)
        else
          dup_url = v.dup
          dup_url.url = copied
          dup_url
        end
      when Time
        v.frozen? ? v : v.dup
      else
        if (defined?(Date) && v.is_a?(Date)) ||
           (defined?(DateTime) && v.is_a?(DateTime))
          v
        elsif defined?(Alchemist::NumericConversion) && v.is_a?(Alchemist::NumericConversion)
          v.value.to_f
        elsif defined?(Money) && v.is_a?(Money)
          SnapshottedMoney.new(v.to_d.to_f, v)
        else
          SnapshottedText.new(v.to_s.dup.freeze)
        end
      end
    end

    def try_write_row_fast(row_number, values, formats)
      n = values.size
      return nil if n > 16_384 || row_number < 0 || row_number >= 1_048_576

      has_fmts = false
      single_fmt_addr = 0
      fmts_is_array = false
      if !formats.nil?
        if formats.is_a?(Libxlsxwriter::Format)
          has_fmts = true
          single_fmt_addr = formats.to_ptr.address
        elsif formats.is_a?(Array)
          has_fmts = true
          fmts_is_array = true
        else
          return nil
        end
      end

      if @fr_cap.nil? || @fr_cap < n
        @fr_cap   = n
        @fr_types = FFI::MemoryPointer.new(:uint8, n)
        @fr_nums  = FFI::MemoryPointer.new(:double, n)
        @fr_strs  = FFI::MemoryPointer.new(:uint64, n)
        @fr_slens = FFI::MemoryPointer.new(:uint32, n)
        @fr_fmts  = FFI::MemoryPointer.new(:uint64, n)
      end
      if @fr_sb.nil?
        @fr_sb_cap = 16_384
        @fr_sb = FFI::MemoryPointer.new(:char, @fr_sb_cap)
      end

      types_ptr = @fr_types
      nums_ptr  = @fr_nums
      strs_ptr  = @fr_strs
      slens_ptr = @fr_slens
      fmts_ptr  = @fr_fmts
      sb        = @fr_sb
      sb_addr   = sb.address
      sb_pos    = 0
      text_flags = @text_column_flags
      base_urls = effective_hlink_count
      row_urls  = 0

      i = 0
      while i < n
        if has_fmts
          if fmts_is_array
            f = formats[i]
            if f.nil?
              fmts_ptr.put_uint64(i * 8, 0)
            elsif f.is_a?(Libxlsxwriter::Format)
              fmts_ptr.put_uint64(i * 8, f.to_ptr.address)
            else
              return nil
            end
          else
            fmts_ptr.put_uint64(i * 8, single_fmt_addr)
          end
        end

        v = values[i]
        if text_flags && text_flags[i] && !v.nil?
          return nil unless v.instance_of?(String) || v.instance_of?(Integer) || v.instance_of?(Float) || v.instance_of?(Symbol) || v.is_a?(TrueClass) || v.is_a?(FalseClass)
          s = v.instance_of?(String) ? v : v.to_s
          return nil if !s.valid_encoding? || (s.encoding != Encoding::UTF_8 && !s.ascii_only?) || s.include?("\0")
          return nil if !s.ascii_only? && (s.include?("\uFFFE") || s.include?("\uFFFF"))
          slen = s.bytesize
          return nil if slen > 32_767 && s.length > 32_767
          if slen == 0
            types_ptr.put_uint8(i, 3)
          else
            if sb_pos + slen + 1 > @fr_sb_cap
              sb, sb_addr = grow_fast_str_buf!(sb, sb_addr, sb_pos, slen, i, types_ptr, strs_ptr)
            end
            sb.put_bytes(sb_pos, s)
            sb.put_uint8(sb_pos + slen, 0)
            types_ptr.put_uint8(i, 2)
            strs_ptr.put_uint64(i * 8, sb_addr + sb_pos)
            slens_ptr.put_uint32(i * 4, slen)
            sb_pos += slen + 1
          end
        elsif v.is_a?(Float)
          return nil unless v.finite?
          types_ptr.put_uint8(i, 1)
          nums_ptr.put_float64(i * 8, v)
        elsif v.is_a?(Integer)
          fv = v.to_f
          return nil unless fv.finite?
          types_ptr.put_uint8(i, 1)
          nums_ptr.put_float64(i * 8, fv)
        elsif v.nil?
          types_ptr.put_uint8(i, 3)
        elsif v.is_a?(String)
          return nil if !v.valid_encoding? || (v.encoding != Encoding::UTF_8 && !v.ascii_only?) || v.include?("\0")
          return nil if !v.ascii_only? && (v.include?("\uFFFE") || v.include?("\uFFFF"))
          slen = v.bytesize
          return nil if slen > 32_767 && v.length > 32_767
          if slen == 0
            types_ptr.put_uint8(i, 3)
          elsif v.start_with?("http://", "https://")
            return nil if slen > MAX_FAST_URL_BYTES || !v.ascii_only?
            # Any ASCII URL <= 693 bytes cannot exceed 2,079 chars even if every
            # character percent-escapes (+2 bytes). Longer URLs with escapable chars
            # delegate to write_value so Ruby/C hyperlink accounting stays exact.
            return nil if slen > 693 && v.match?(/[ "<>\[\]`^{}%]/)
            if sb_pos + slen + 1 > @fr_sb_cap
              sb, sb_addr = grow_fast_str_buf!(sb, sb_addr, sb_pos, slen, i, types_ptr, strs_ptr)
            end
            sb.put_bytes(sb_pos, v)
            sb.put_uint8(sb_pos + slen, 0)
            types_ptr.put_uint8(i, (base_urls + row_urls >= MAX_WORKSHEET_URLS) ? 2 : 4)
            strs_ptr.put_uint64(i * 8, sb_addr + sb_pos)
            slens_ptr.put_uint32(i * 4, slen)
            sb_pos += slen + 1
            row_urls += 1
          elsif v.start_with?("ftp://", "mailto:")
            return nil
          elsif (v.end_with?("%") && v.match?(PERCENT_REGEX)) || (v.include?(":") && v.match?(TIME_24H_REGEX))
            return nil
          else
            if sb_pos + slen + 1 > @fr_sb_cap
              sb, sb_addr = grow_fast_str_buf!(sb, sb_addr, sb_pos, slen, i, types_ptr, strs_ptr)
            end
            sb.put_bytes(sb_pos, v)
            sb.put_uint8(sb_pos + slen, 0)
            types_ptr.put_uint8(i, 2)
            strs_ptr.put_uint64(i * 8, sb_addr + sb_pos)
            slens_ptr.put_uint32(i * 4, slen)
            sb_pos += slen + 1
          end
        else
          return nil
        end
        i += 1
      end

      err = Libxlsxwriter.worksheet_write_row_fast(
        self, row_number, n, types_ptr, nums_ptr, strs_ptr, slens_ptr,
        has_fmts ? fmts_ptr : nil
      )
      if err == :no_error && row_urls > 0
        c_urls = Libxlsxwriter.worksheet_get_hlink_count(self)
        @url_counter = c_urls if c_urls > @url_counter
      end
      err
    end

    def grow_fast_str_buf!(sb, old_addr, sb_pos, need_len, filled_cols, types_ptr, strs_ptr)
      @fr_sb_cap = [@fr_sb_cap * 2, sb_pos + need_len + 1024].max
      new_sb = FFI::MemoryPointer.new(:char, @fr_sb_cap)
      new_sb.put_bytes(0, sb.get_bytes(0, sb_pos)) if sb_pos > 0
      @fr_sb = new_sb
      new_addr = new_sb.address
      delta = new_addr - old_addr
      j = 0
      while j < filled_cols
        t = types_ptr.get_uint8(j)
        if t == 2 || t == 4
          strs_ptr.put_uint64(j * 8, strs_ptr.get_uint64(j * 8) + delta)
        end
        j += 1
      end
      [new_sb, new_addr]
    end

    public

    def auto_width?
      defined?(@auto_width) && @auto_width
    end

    def auto_width=(v)
      @auto_width = v
      @column_widths = {}
    end

    def calculated_column_widths
      @column_widths || {}
    end

    def write_value(row_number, cell_number, value, format = nil)

      if workbook.constant_memory? && row_number < @last_row_number
        raise ArgumentError, "Can not write to saved row in constant_memory mode (attempted row: #{row_number}, last saved row: #{last_row_number})"
      end
      return :error_worksheet_index_out_of_range if row_number < 0 || row_number >= 1_048_576

      err = if value.is_a?(Numeric)
        fv = value.to_f
        if !fv.finite?
          :error_parameter_validation
        else
          write_number(row_number, cell_number, fv, format)
        end

      elsif value.is_a?(String) && value.length > 32_767
        :error_max_string_length_exceeded

      elsif value.is_a?(String) && value.match(/\A(\d|\.)*%\z/) # Percentages. e.g. "99%", "99.0003%", "99.00003%" but not "My percentage is 99.003%" or a multi-line note whose last line is "100%". \A and \z anchor the whole String; ^ and $ would match at any line boundary.
        value = value.delete_suffix( "%" )
        decimal_places = value.split( "." ).second&.size || 2 # Defaults to 2 decimal places if none are provided in the String.
        format ||= workbook.number_format("0." + ( "0" * decimal_places ) + "%")
        fv = (value.to_d / 100).to_f
        if !fv.finite?
          :error_parameter_validation
        else
          write_number(row_number, cell_number, fv, format)
        end

      elsif defined?(Date) && value.is_a?(Date)
        format ||= workbook.number_format("yyyy-mm-dd")
        write_datetime(row_number, cell_number, FastExcel.lxw_datetime(value.to_datetime), format)

      elsif value.is_a?(Time) || defined?(DateTime) && value.is_a?(DateTime)
        format ||= workbook.number_format("yyyy-mm-dd hh:mm:ss")
        write_datetime(row_number, cell_number, FastExcel.lxw_datetime(value.to_datetime), format)

      elsif value.is_a?(String) && value.match(/\A(?:[01]\d|2[0123]):(?:[012345]\d):(?:[012345]\d)\z/) # 24 hour times provided in the exact format hh:mm:ss and nothing else in the String, so a multi-line note whose last line is "14:30:00" stays a String.
        format ||= workbook.number_format("hh:mm:ss")
        fraction_of_the_day = Time.parse( value ).seconds_since_midnight / 86_400 # 86400 seconds in a 24 hour day.
        write_number( row_number, cell_number, fraction_of_the_day, format )

      elsif value.is_a?(TrueClass) || value.is_a?(FalseClass)
        write_boolean(row_number, cell_number, value ? 1 : 0, format)

      elsif value.is_a?(FastExcel::Formula)
        write_formula(row_number, cell_number, value.fml, format)

      elsif value.is_a?(FastExcel::URL)
        url_str = value.url.to_s
        res = if url_str.length > 32_767
          :error_max_string_length_exceeded
        elsif effective_hlink_count >= MAX_WORKSHEET_URLS || !WorksheetExt.url_fits?(url_str)
          # Exceeded the maximum URLs in a worksheet (65,530) or Excel's URL length limit (2,079), measured as C measures it.
          write_string(row_number, cell_number, url_str, format)
        else
          url_err = write_url(row_number, cell_number, url_str, format)
          if url_err == :error_worksheet_max_url_length_exceeded
            write_string(row_number, cell_number, url_str, format)
          else
            @url_counter += 1 if url_err == :no_error
            url_err
          end
        end
        add_text_width(value.url, format, cell_number) if auto_width?
        res

      elsif value.is_a?(String) && (value.start_with?("http://") || value.start_with?("https://") || value.start_with?("ftp://") || value.start_with?("mailto:")) # URLs passed in as a String without using FastExcel::URL.
        if value.length > 32_767
          :error_max_string_length_exceeded
        elsif effective_hlink_count >= MAX_WORKSHEET_URLS || !WorksheetExt.url_fits?(value)
          # Exceeded the maximum URLs in a worksheet (65,530) or Excel's URL length limit (2,079), measured as C measures it.
          write_string(row_number, cell_number, value.to_s, format)
        else
          url_err = write_url(row_number, cell_number, value, format)
          if url_err == :error_worksheet_max_url_length_exceeded
            write_string(row_number, cell_number, value.to_s, format)
          else
            @url_counter += 1 if url_err == :no_error
            url_err
          end
        end

      elsif value.is_a?(SnapshottedMoney)
        format ||= workbook.number_format("$#,##0.00")
        fv = value.amount
        fv.finite? ? write_number(row_number, cell_number, fv, format) : :error_parameter_validation

      elsif defined?(Alchemist::NumericConversion) && value.is_a?(Alchemist::NumericConversion)
        fv = value.value.to_f
        fv.finite? ? write_number(row_number, cell_number, fv, format) : :error_parameter_validation

      elsif defined?(Money) && value.is_a?(Money)
        format ||= workbook.number_format("$#,##0.00")
        fv = value.to_d.to_f
        fv.finite? ? write_number(row_number, cell_number, fv, format) : :error_parameter_validation

      else
        res = write_string(row_number, cell_number, value.to_s, format)
        add_text_width(value, format, cell_number) if auto_width?
        res
      end

      @last_row_number = row_number if err == :no_error && row_number > @last_row_number
      err
    end

    def add_text_width(value, format, cell_number)
      font_size = 0
      if format
        font_size = format.font_size
      end

      if font_size == 0
        if @col_formats[cell_number] && @col_formats[cell_number].font_size
          font_size = @col_formats[cell_number].font_size
        end
      end

      if font_size == 0
        font_size = workbook.default_format.font_size
      end

      font_size = 13 if font_size == nil || font_size == 0

      scale = 0.08
      new_width = (scale * font_size * value.to_s.length )
      @column_widths[cell_number] = if new_width > (@column_widths[cell_number] || 0)
        new_width
      else
        @column_widths[cell_number]
      end
    end

    def append_row(values, formats = nil)
      next_row = @last_row_number + 1
      result = write_row(next_row, values, formats)
      @last_row_number = next_row if next_row > @last_row_number
      result
    end

    def <<(values)
      append_row(values)
    end

    def last_row_number
      @last_row_number
    end

    def set_column(start_col, end_col, width = nil, format = nil)
      super(start_col, end_col, width || DEF_COL_WIDTH, format)

      return unless format
      start_col.upto(end_col) do |i|
        @col_formats[i] = format
      end
    end

    def set_column_width(col, width)
      set_column(col, col, width, @col_formats[col])
    end

    def set_columns_width(start_col, end_col, width)
      start_col.upto(end_col) do |i|
        set_column_width(i, width)
      end
    end

    def enable_filters!(start_col: 0, end_col:)
      autofilter(0, start_col, @last_row_number, end_col)
    end

    def close
      if auto_width?
        @column_widths.transform_values!{ |width| width || DEF_COL_WIDTH }.each do |num, width|
          set_column_width(num, width + 0.2)
        end
      end
    end
  end

  module FormatExt
    include AttributeHelper

    [:font_size, :underline, :font_script, :rotation, :indent, :pattern, :border].each do |prop|
      define_method(prop) do
        self[prop]
      end
      define_method("#{prop}=") do |value|
        send("set_#{prop}", value)
      end
    end

    [:bold, :italic, :font_outline, :font_shadow, :hidden, :text_wrap, :font_strikeout, :shrink, :text_justlast].each do |prop|
      define_method(prop) do
        self[prop]
      end
      define_method("#{prop}=") do |value|
        value ? send("set_#{prop}") : self[prop] = false
      end
    end

    [:num_format, :font_name].each do |prop|
      define_method(prop) do
        self[prop].to_ptr.read_string
      end

      define_method("#{prop}=") do |value|
        send("set_#{prop}", value)
      end
    end

    ALIGN_ENUM = Libxlsxwriter.enum_type(:format_alignments)

    # Can be called as:
    #
    #  format.align = :align_center
    #  format.align = "align_center"
    #  format.align = :center
    #  format.align = :align_center
    #  format.align = {v: "center", h: "center"}
    #
    # Possible values:
    #
    #   :align_none, :align_left, :align_center, :align_right, :align_fill, :align_justify,
    #   :align_center_across, :align_distributed, :align_vertical_top, :align_vertical_bottom,
    #   :align_vertical_center, :align_vertical_justify, :align_vertical_distributed
    #
    def align=(value)
      value = value.to_sym if value.is_a?(String)

      if value.is_a?(Symbol)
        if ALIGN_ENUM.find(value)
          set_align(value)
        elsif ALIGN_ENUM.find(prefixed = "align_#{value}".to_sym)
          set_align(prefixed)
        else
          raise ArgumentError, "Can not set align = #{value.inspect}, possible values are: #{ALIGN_ENUM.symbols}"
        end
      elsif value.is_a?(Hash)
        if value[:horizontal]
          self.align = "align_#{value[:horizontal].to_s.sub(/^align_/, '')}".to_sym
        end
        if value[:h]
          self.align = "align_#{value[:h].to_s.sub(/^align_/, '')}".to_sym
        end
        if value[:vertical]
          self.align = "align_vertical_#{value[:vertical].to_s.sub(/^align_vertical_/, '')}".to_sym
        end
        if value[:v]
          self.align = "align_vertical_#{value[:v].to_s.sub(/^align_vertical_/, '')}".to_sym
        end
        possible = [:horizontal, :h, :vertical, :v]
        extras = value.keys - possible
        if extras.size > 0
          raise ArgumentError, "Not allowed keys for align: #{extras.inspect}, possible keys: #{possible.inspect}"
        end
      else
        raise ArgumentError, "value must be a symbol or a hash"
      end
    end

    def align
      {
        horizontal: ALIGN_ENUM.find(self[:text_h_align]),
        vertical:   ALIGN_ENUM.find(self[:text_v_align])
      }
    end

    [:font_color, :bg_color, :fg_color, :bottom_color, :diag_color, :left_color, :right_color, :top_color].each do |prop|
      define_method("#{prop}=") do |value|
        send("set_#{prop}", FastExcel.color_to_hex(value))
      end
      define_method(prop) do
        self[prop]
      end
    end

    [:bottom_color, :left_color, :right_color, :top_color].each do |prop|
      alias_method :"border_#{prop}=", :"#{prop}="
      alias_method :"border_#{prop}", :"#{prop}"
    end

    BORDER_ENUM = Libxlsxwriter.enum_type(:format_borders)

    [:bottom, :diag_border, :left, :right, :top].each do |prop|
      define_method("#{prop}=") do |value|

        send("set_#{prop}", border_value(value))
      end
      define_method(prop) do
        BORDER_ENUM.find(self[prop])
      end

      unless prop == :diag_border
        alias_method :"border_#{prop}=", :"#{prop}="
        alias_method :"border_#{prop}", :"#{prop}"
      end
    end

    def border_value(value)
      # if a number
      return value if value.is_a?(Numeric) && BORDER_ENUM.find(value)

      orig_value = value
      value = value.to_sym if value.is_a?(String)

      return BORDER_ENUM.find(value) if BORDER_ENUM.find(value)
      return BORDER_ENUM.find(:"border_#{value}") if BORDER_ENUM.find(:"border_#{value}")

      short_symbols = BORDER_ENUM.symbols.map {|s| s.to_s.sub(/^border_/, '').to_sym }
      raise ArgumentError, "Unknown value #{orig_value.inspect} for border. Possible values: #{short_symbols}"
    end

    def set_font_size(value)
      if value < 0
        raise ArgumentError, "font size should be >= 0 (use 0 for user default font size)"
      end
      super(value)
    end

    def font_family
      font_name
    end

    def font_family=(value)
      self.font_name = value
    end
  end
end

Libxlsxwriter::Workbook.instance_eval do
  include FastExcel::WorkbookExt
end

Libxlsxwriter::Format.instance_eval do
  include FastExcel::FormatExt
end

Libxlsxwriter::Worksheet.instance_eval do
  include FastExcel::WorksheetExt
end
