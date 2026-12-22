#!/usr/bin/perl -w
use warnings;
use strict;

package Spreadsheet::Nifty::XLSB::SheetReader;

use Spreadsheet::Nifty::XLSB::BinaryIndex;
use Spreadsheet::Nifty::BIFF::FormulaDecoder;

my $formulaDecoder = Spreadsheet::Nifty::BIFF::FormulaDecoder->new(Spreadsheet::Nifty::BIFF::Constants::BIFF_V12);

# === Class methods ===

sub new()
{
  my $class = shift();
  my ($workbook, $index, $partname) = @_;

  my $self = {};
  $self->{workbook}       = $workbook;
  $self->{relationships}  = undef;
  $self->{binaryIndex}    = undef;
  $self->{sheetIndex}     = $index;
  $self->{partname}       = $partname;
  $self->{debug}          = $workbook->{debug};
  $self->{records}        = undef;
  $self->{rowIndex}       = 0;
  $self->{offsets}        = {};
  $self->{meta}           = {};
  $self->{epilogue}       = {};
  $self->{rowHeader}      = undef;  # BrtRowHdr or BrtEndSheetData
  $self->{protection}     = undef;  # BrtSheetProtection or BrtSheetProtectionIso
  $self->{props}          = {};  # BrtWsProp
  $self->{sharedFormulas} = {};

  bless($self, $class);

  return $self;
}

# === Instance methods ===

sub open()
{
  my $self = shift();

  my $reader = $self->{workbook}->{zipPackage}->openMember($self->{partname});
  (!$reader) && die("Couldn't open member '$self->{partname}'\n");

  $self->{records} = Spreadsheet::Nifty::XLSB::RecordReader->new($reader);

  # Read relationships
  ($self->{debug}) && printf("SheetReader read relationships\n");
  $self->{relationships} = $self->{workbook}->{zipPackage}->readRelationshipsMember($self->{workbook}->{zipPackage}->partnameToRelationshipsPart($self->{partname}));

  # Read binary index
  ($self->{debug}) && printf("SheetReader read binary index\n");
  $self->readBinaryIndex();

  # Read initial records
  ($self->{debug}) && printf("SheetReader read initial records\n");
  $self->readPrologue();

  return;
}

# Read initial records up until sheet data begins, and records the first row header.
sub readPrologue()
{
  my $self = shift();

  # Ensure we're at the start of the file
  $self->{records}->rewind();

  # Read records up until 'BrtBeginSheetData'
  while (my $rec = $self->{records}->read())
  {
    ($self->{debug}) && printf("SheetReader readPrologue(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    ($self->{debug}) && ($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::WS_PROP)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $wsprop = $decoder->decodeHash(['flags:u24', 'brtcolorTab:bytes[8]', 'rwSync:bytes[4]', 'colSync:bytes[4]', 'strName:XLWideString']);
      $self->{props} = $wsprop;
      ($self->{debug}) && print main::Dumper('wsprop', $wsprop);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::WS_DIM)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $wsdim = $decoder->decodeHash(['minrow:u32', 'maxrow:u32', 'mincol:u32', 'maxcol:u32']);
      $self->{dimensions} = $wsdim;
      ($self->{debug}) && print main::Dumper('wsdim', $wsdim);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::BEGIN_SHEET_DATA)
    {
      $self->{offsets}->{beginSheetData} = $rec->offset();
      $self->readRowHeader();
      return;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN)
    {
      $self->skipCompatibilityContainer($rec);
    }
  }

  return;
}

sub readEpilogue()
{
  my $self = shift();

  # Save our original rowHeader so we can seek back when done
  my $oldRowHeader = $self->{rowHeader};

  $self->seekEpilogue();

  while (my $rec = $self->{records}->read())
  {
    ($self->{debug}) && printf("SheetReader readPrologue(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    ($self->{debug}) && ($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::SHEET_PROTECTION_ISO)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $protection = $decoder->decodeHash(['spinCount:u32', ':bytes[64]']);  # TODO: Flag fields
      my $hashLength = $decoder->decodeField('u32');
      $protection->{hash} = $decoder->getBytes($hashLength);
      my $saltLength = $decoder->decodeField('u32');
      $protection->{salt} = $decoder->getBytes($saltLength);
      $protection->{type} = $decoder->decodeField('XLNullableWideString');

      #print main::Dumper($protection);
      $self->{epilogue}->{protection} = {type => $rec->type(), data => $protection};
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::SHEET_PROTECTION)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $protection = $decoder->decodeHash(['hash:u16']);  # TODO: Flag fields
      $protection->{type} = 'excel16';

      $self->{epilogue}->{protection} = {type => $rec->type(), data => $protection};
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::BEGIN_D_VALS)
    {
      $self->readDataValidations($rec);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::BEGIN_D_VALS_14)
    {
      $self->readDataValidations14($rec);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET)
    {
      last;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN)
    {
      $self->skipCompatibilityContainer($rec);
    }
  }

  # Try to return the read position to where it was.
  if (defined($oldRowHeader))
  {
    $self->seekFollowingRowByOffset($oldRowHeader->{offset});
  }
  else
  {
    $self->seekStartOfSheetData();
  }

  return;
}

sub readDataValidations($)
{
  my $self = shift();
  my ($rec) = @_;

  if (!defined($self->{epilogue}->{dataValidations}))
  {
    $self->{epilogue}->{dataValidations} = {header => undef, validations => []};
  }

  # Decode the header
  my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
  $self->{epilogue}->{dataValidations}->{header} = Spreadsheet::Nifty::XLSB::Decode::decodeBeginDVals($decoder);

  while (my $rec = $self->{records}->read())
  {
    #printf("SheetReader readDataValidations(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    #($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::D_VAL)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $dVal = Spreadsheet::Nifty::XLSB::Decode::decodeDVal($decoder);
      push(@{$self->{epilogue}->{dataValidations}->{validations}}, $dVal);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_D_VALS)
    {
      return !!1;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN)
    {
      $self->skipCompatibilityContainer($rec);
    }
  }

  return !!0;  # Never saw END_D_VALS?
}

# This is an updated style of data validations that can handle cross-sheet
#  references. The original style is normally written if possible.
sub readDataValidations14($)
{
  my $self = shift();
  my ($rec) = @_;

  if (!defined($self->{epilogue}->{dataValidations}))
  {
    $self->{epilogue}->{dataValidations} = {header => undef, validations => []};
  }

  # Decode the header
  my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
  $self->{epilogue}->{dataValidations}->{header} = Spreadsheet::Nifty::XLSB::Decode::decodeBeginDVals14($decoder);

  while (my $rec = $self->{records}->read())
  {
    #printf("SheetReader readDataValidations(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    #($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::D_VAL_14)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $dVal14 = Spreadsheet::Nifty::XLSB::Decode::decodeDVal14($decoder);
      push(@{$self->{epilogue}->{dataValidations}->{validations}}, $dVal14);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_D_VALS_14)
    {
      return !!1;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN)
    {
      $self->skipCompatibilityContainer($rec);
    }
  }

  return !!0;  # Never saw END_D_VALS_14?
}

sub readEpilogueIfNeeded()
{
  my $self = shift();

  ($self->{meta}->{epilogueRead}) && return !!1;  # Already read it

  return $self->readEpilogue();
}

# Given a byte offset, which must be the start of a record, reads up until the next row header.
# TODO: Maybe a better name. seekRowHeaderFollowingOffset()?
sub seekFollowingRowByOffset($)
{
  my $self = shift();
  my ($offset) = @_;

  $self->{rowHeader} = undef;

  $self->{records}->seek($offset);

  $self->readRowHeader();
  return;
}

sub readBinaryIndex()
{
  my $self = shift();

  # Find workbook's binary index relationship
  my $rel = $self->{workbook}->{zipPackage}->getRelationshipByType($self->{relationships}, $Spreadsheet::Nifty::ZIPPackage::namespaces->{binaryIndex});
  (!defined($rel)) && return !!0;

  my $member =  $self->{workbook}->{zipPackage}->openMember($rel->{partname});
  (!$member) && die("Couldn't open member '$rel->{partname}'\n");

  my $index = Spreadsheet::Nifty::XLSB::BinaryIndex->new();
  (!$index->read($member)) && return !!0;

  $self->{binaryIndex} = $index;
  return !!1;
}

sub seekStartOfSheetData()
{
  my $self = shift();

  # If we remember where the start was, just jump back there
  if (defined($self->{offsets}->{beginSheetData}))
  {
    $self->{rowHeader} = undef;
    $self->{records}->seek($self->{offsets}->{beginSheetData});

    my $rec = $self->{records}->read();
    if ($rec->type() == Spreadsheet::Nifty::XLSB::RecordTypes::BEGIN_SHEET_DATA)
    {
      $self->readRowHeader();
      return !!1;
    }
  }

  # Fall back to reading from the beginning of the file
  $self->readPrologue();
  return !!1;
}

# Positions us past the end of the sheet data.
sub seekEpilogue()
{
  my $self = shift();

  # If the end of sheet data position is known, just use that
  if (defined($self->{offsets}->{endSheetData}))
  {
    ($self->{debug}) && printf("seekEpilogue(): Cached sheet end offset: %ld\n", $self->{offsets}->{endSheetData});
    $self->seekFollowingRowByOffset($self->{offsets}->{endSheetData});
    (defined($self->{rowHeader}) && ($self->{rowHeader}->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA)) && return;  # It worked
  }

  # If we have a binary index, use it to skip over the sheet data
  if (defined($self->{binaryIndex}))
  {
    my $offset = $self->{binaryIndex}->getFinalOffset();
    ($self->{debug}) && printf("seekEpilogue(): Binary index final offset: %ld\n", $offset);
    $self->seekFollowingRowByOffset($offset);
    (defined($self->{rowHeader}) && ($self->{rowHeader}->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA)) && return;  # It worked
  }

  # Sequentially skip over any remaining row data
  ($self->{debug}) && printf("seekEpilogue(): Cannot use index, time for sequential skip...\n");
  while ($self->skipRow()) { ; }
  ($self->{debug}) && printf("seekEpilogue(): Resting place: %ld\n", $self->{records}->tell());

  return;
}

# TODO: Rename to getProtection()?
sub readProtection()
{
  my $self = shift();

  $self->readEpilogueIfNeeded();

  return $self->{epilogue}->{protection}->{data};
}

# Reads records up until BrtRowHdr or BrtEndSheetData
# TODO: Rename to readNextRowHeader()?
sub readRowHeader()
{
  my $self = shift();

  my $rowHdr;
  my $row = [];

  while (my $rec = $self->{records}->read())
  {
    ($self->{debug}) && printf("SheetReader readRowHeader(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    ($self->{debug}) && ($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::ROW_HDR)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $rowHdr = $decoder->decodeHash(['row:u32', 'ixfe:u32', 'height:u16', 'flags1:u16', 'flags2:u8', 'ccolspan:u32']);
      $self->{offsets}->{rows}->[$rowHdr->{row}] = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset(), data => $rowHdr};
      ($self->{debug}) && print main::Dumper($rowHdr);
      last;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA)
    {
      $self->{offsets}->{endSheetData} = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset()};
      last;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN)
    {
      $self->skipCompatibilityContainer($rec);
    }
  }

  return;
}

# Given a cell record, returns a cell structure, or undef.
sub decodeCell($)
{
  my $self = shift();
  my ($rec) = @_;

  my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
  my $cell;

  my $recType = $rec->type();
  if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_BLANK)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_NULL;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_BOOL)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:u8']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_BOOL;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_ERROR)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:u8']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_ERR;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_ST)  # String by value
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:XLWideString']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_STR;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_RSTRING)  # Rich string
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'flags2:u8', 'value:XLWideString']);  # TODO: More fields
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_STR;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_REAL)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:f64']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_NUM;
    #printf("  Real: %g\n", $cell->{value});
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_ISST)  # String via reference to shared string table
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:u32']);
    my $str = $self->{workbook}->{sharedStrings}->[$cell->{value}]->{string};
    ($self->{debug}) && printf("Interned string: %s\n", $str);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_STR;
    $cell->{value}    = $str;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::CELL_RK)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8']);
    my $value = Spreadsheet::Nifty::Utils->translateRk($decoder->decodeField('u32'));
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_NUM;
    $cell->{value} = $value;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FMLA_BOOL)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:u8', 'flags2:u16', 'formula:ParsedFormula']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_BOOL;
    #print main::Dumper($cell, unpack('H*', $cell->{formula}->{tokenStream}));
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FMLA_ERROR)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:u8', 'flags2:u16', 'formula:ParsedFormula']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_ERR;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FMLA_NUM)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:f64', 'flags2:u16', 'formula:ParsedFormula']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_NUM;
  }
  elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FMLA_STRING)
  {
    $cell = $decoder->decodeHash(['column:u32', 'iStyleRef:u24', 'flags:u8', 'value:XLWideString', 'flags2:u16', 'formula:ParsedFormula']);
    $cell->{dataType} = Spreadsheet::Nifty::TYPE_STR;
  }

  (!defined($cell)) && return undef;

  $cell->{type} = $recType;
  
  return $cell;
}

# Given a BrtFRTBegin or BrtACBegin record, skips records until the end of the container is reached.
sub skipCompatibilityContainer($)
{
  my $self = shift();
  my ($begin) = @_;

  while (1)
  {
    my $rec = $self->{records}->read();
    (!defined($rec)) && last;  # No more records

    ($self->{debug}) && printf("SheetReader skipCompatibilityContainer(): REC type %d  size %d  name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');

    my $recType = $rec->type();
    if (($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FRT_BEGIN) ||
        ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN))
    {
      # Nested container
      $self->skipCompatibilityContainer($rec);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FRT_END)
    {
      ($begin->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::FRT_BEGIN) || die("Unexpected BrtFRTEnd record");
      return !!1;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_END)
    {
      ($begin->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN) || die("Unexpected BrtACEnd record");
      return !!1;
    }
  }

  die("Unexpected EOF while skipping compatibility container. Container type '$begin->{name}'.");
}

sub recordSharedFormula($)
{
  my $self = shift();
  my ($shared) = @_;

  my $key = sprintf("%d:%d", $shared->{minCol}, $shared->{minRow});

  # TODO: Wrap in eval {}?
  # TODO: Decode lazily from getSharedFormula?
  my $formula = $formulaDecoder->decode($shared->{formula}->{tokenStream}, $shared->{formula}->{extraStream});
  $self->{sharedFormulas}->{$key} = $formula;

  #print main::Dumper('recordSharedFormula', $shared, $formula);

  return;
}

sub getSharedFormula($$)
{
  my $self = shift();
  my ($col, $row) = @_;

  my $key = sprintf("%d:%d", $col, $row);
  #print main::Dumper('getSharedFormula', $col, $row, $key, $self->{sharedFormulas});
  return $self->{sharedFormulas}->{$key};
}

sub getExternalSheetReference($)
{
  my $self = shift();
  my ($index) = @_;

  my $ref = $self->{workbook}->getExternalSheetReference($index);
  (!defined($ref)) && return undef;

  if ($ref->{externalLink}->{type} eq 'workbook-self')
  {
    return {type => 'workbook-self', minSheet => $ref->{externalSheet}->{minSheet}, maxSheet => $ref->{externalSheet}->{maxSheet}}
  }

  ...;
}

# Reads a row of cells
sub readRowInternal()
{
  my $self = shift();

  my $row = [];

  while (1)
  {
    my $rec = $self->{records}->read();
    (!defined($rec)) && last;  # No more records

    ($self->{debug}) && printf("SheetReader readRowInternal(): offset %ld  REC type %d  size %d  name %s\n", $rec->offset(), $rec->type(), $rec->size(), $rec->name() // '?');
    ($self->{debug}) && ($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::ROW_HDR)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $rowHdr = $decoder->decodeHash(['row:u32', 'ixfe:u32', 'height:u16', 'flags1:u16', 'flags2:u8', 'ccolspan:u32']);
      $self->{offsets}->{rows}->[$rowHdr->{row}] = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset(), data => $rowHdr};
      ($self->{debug}) && print main::Dumper($rowHdr);
      last;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA)
    {
      $self->{offsets}->{endSheetData} = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset()};
      last;
    }
    elsif (($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FRT_BEGIN) ||
           ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN))
    {
      # Future record or alternate content container
      $self->skipCompatibilityContainer($rec);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::SHR_FMLA)
    {
      # Non-array shared formula
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $shared = $decoder->decodeHash(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32', 'formula:ParsedFormula']);
      $shared->{isArray} = !!0;
      $self->recordSharedFormula($shared);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::ARR_FMLA)
    {
      # Array shared formula
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $shared = $decoder->decodeHash(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32', 'flags:u8', 'formula:ParsedFormula']);
      $shared->{isArray} = !!0;
      $self->recordSharedFormula($shared);
    }
    else
    {
      my $cell = $self->decodeCell($rec);
      (!defined($cell)) && next;

      (!defined($cell->{column})) && die("Returned cell with no column?");
      $cell->{row} = $self->{rowHeader}->{data}->{row};
      $row->[$cell->{column}] = $cell;
    }
  }

  return $row;
}

sub tellRow()
{
  my $self = shift();

  return $self->{rowIndex};
}

sub seekRow($)
{
  my $self = shift();
  my ($rowIndex) = @_;

  ($self->{debug}) && printf("seekRow() to rowIndex %d\n", $rowIndex);

  # Trivial case
  if ($self->{rowIndex} == $rowIndex)
  {
    ($self->{debug}) && printf("  seekRow(): Already at target row.\n");
    return;
  }

  # If the target row is "close" in front of us, it's probably more efficient
  #  to just skip forward rather than repositioning with the index.
  use constant CLOSE_SEEK_ROW_COUNT => 128;

  # Ensure our position is somewhere before the target row
  if (defined($self->{rowHeader}) &&
      defined($self->{rowHeader}->{data}->{row}) &&
      ($rowIndex >= $self->{rowHeader}->{data}->{row}) &&
      ($rowIndex < ($self->{rowHeader}->{data}->{row} + CLOSE_SEEK_ROW_COUNT)))
  {
    # Target row is ahead of us and "close", so don't bother with binary index
    ($self->{debug}) && printf("  seekRow(): Target row is ahead and close\n");
  }
  elsif (defined($self->{offsets}->{rows}->[$rowIndex]))
  {
    # We already encountered this row and know its offset
    ($self->{debug}) && printf("  seekRow(): Target row offset is cached\n");
    $self->seekFollowingRowByOffset($self->{offsets}->{rows}->[$rowIndex]);
  }
  elsif (defined($self->{binaryIndex}) && defined(my $block = $self->{binaryIndex}->getBlockByRowIndex($rowIndex)))
  {
    # We have a binary index with a block covering this row, so try to use it to position ourselves before the row
    ($self->{debug}) && printf("  seekRow(): Skipping to start of binary index block, row %d offset %ld\n", $block->{minRow}, $block->{offset});
    $self->seekFollowingRowByOffset($block->{offset});
  }
  elsif (defined($self->{rowHeader}) && (!defined($self->{rowHeader}->{data}->{row}) || ($self->{rowHeader}->{data}->{row} > $rowIndex)))
  {
    # Seek back to the beginning
    ($self->{debug}) && printf("  seekRow(): No binary index block, using rewind\n");
    $self->readPrologue();
  }

  (!defined($self->{rowHeader})) && die("No row header?");

  # Read forwards until we have a row at or after our target row
  my $skipCount = 0;
  while (($self->{rowHeader}->{type} != Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA) && ($self->{rowHeader}->{data}->{row} < $rowIndex))
  {
    (!$self->skipRow()) && last;
    $skipCount++;
  }

  $self->{rowIndex} = $rowIndex;
  ($self->{debug}) && printf("  Seeked to row %d, skipCount was %d, next row header %d\n", $rowIndex, $skipCount, $self->{rowHeader}->{data}->{row});

  return;
}

# Skip forward to the next row that contains data.
# This is probably quicker than readRowInternal, because we don't decode
#  cells. But we do decode shared formulas, because they may be referenced
#  later on.
sub skipRow()
{
  my $self = shift();

  (!defined($self->{rowHeader})) && die("No row header?");

  ($self->{rowHeader}->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA) && return !!0;  # No more rows

  while (my $rec = $self->{records}->read())
  {
    (!defined($rec)) && last;  # No more records

    ($self->{debug}) && printf("SheetReader skipRow(): REC type %d size %d name %s\n", $rec->type(), $rec->size(), $rec->name() // '?');
    ($self->{debug}) && ($rec->size()) && printf("  data: %s\n", unpack('H*', $rec->data()));

    my $recType = $rec->type();
    if ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::ROW_HDR)
    {
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $rowHdr = $decoder->decodeHash(['row:u32', 'ixfe:u32', 'height:u16', 'flags1:u16', 'flags2:u8', 'ccolspan:u32']);
      $self->{offsets}->{rows}->[$rowHdr->{row}] = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset(), data => $rowHdr};
      ($self->{debug}) && print main::Dumper($rowHdr);
      last;
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA)
    {
      $self->{offsets}->{endSheetData} = $rec->offset();
      $self->{rowHeader} = {type => $rec->type(), offset => $rec->offset()};
      last;
    }
    elsif (($recType == Spreadsheet::Nifty::XLSB::RecordTypes::FRT_BEGIN) ||
           ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::AC_BEGIN))
    {
      # Future record or alternate content container
      $self->skipCompatibilityContainer($rec);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::SHR_FMLA)
    {
      # Non-array shared formula
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $shared = $decoder->decodeHash(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32', 'formula:ParsedFormula']);
      $shared->{isArray} = !!0;
      $self->recordSharedFormula($shared);
    }
    elsif ($recType == Spreadsheet::Nifty::XLSB::RecordTypes::ARR_FMLA)
    {
      # Array shared formula
      my $decoder = Spreadsheet::Nifty::XLSB::Decode->decoder($rec->data());
      my $shared = $decoder->decodeHash(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32', 'flags:u8', 'formula:ParsedFormula']);
      $shared->{isArray} = !!1;
      $self->recordSharedFormula($shared);
    }
  }

  return !!1;
}

sub readRow()
{
  my $self = shift();

  (!defined($self->{rowHeader})) && die("No row header?");

  ($self->{rowHeader}->{type} == Spreadsheet::Nifty::XLSB::RecordTypes::END_SHEET_DATA) && return undef;  # No more rows

  ($self->{rowIndex} > $self->{rowHeader}->{data}->{row}) && die("Unordered row headers?");

  if ($self->{rowIndex} < $self->{rowHeader}->{data}->{row})
  {
    # We haven't yet reached the next row containing data
    $self->{rowIndex}++;
    return [];
  }

  my $row = $self->readRowInternal();
  (!defined($row)) && return undef;  # Out of rows

  $self->{rowIndex}++;
  return $row;
}

sub readRowData()
{
  my $self = shift();

  my $row = $self->readRow();
  (!defined($row)) && return undef;  # Out of rows

  $row = [ map({ defined($_) ? $_->{v} : undef } @{$row}) ];  # Throw away everything but values

  return $row;
}

sub getName()
{
  my $self = shift();

  return $self->{workbook}->getSheetNames()->[$self->{sheetIndex}];
}

sub getRowDimensions()
{
  my $self = shift();

  return [$self->{dimensions}->{minrow}, $self->{dimensions}->{maxrow}];
}

sub getColDimensions()
{
  my $self = shift();

  return [$self->{dimensions}->{mincol}, $self->{dimensions}->{maxcol}];
}

sub workbook()
{
  my $self = shift();

  return $self->{workbook};
}

# Transforms a decoded DVal or DVal14 record into a DataValidation object.
sub transformValidation($)
{
  my $self = shift();
  my ($dVal) = @_;

  my $validation = {};

  $validation->{type} = $dVal->{flags} & 0xF;
  $validation->{refs} = $dVal->{refs};
  $validation->{errorStyle} = ($dVal->{flags} >> 4) & 0x7;
  $validation->{operator} = ($dVal->{flags} >> 19) & 0xF;

  my $flags = 0;
  $flags |= ($dVal->{flags} & 0x000100) ? Spreadsheet::Nifty::DataValidation::FLAG_ALLOW_BLANK : 0;
  $flags |= ($dVal->{flags} & 0x000200) ? 0 : Spreadsheet::Nifty::DataValidation::FLAG_SHOW_COMBO_BOX;
  $flags |= ($dVal->{flags} & 0x040000) ? Spreadsheet::Nifty::DataValidation::FLAG_SHOW_INPUT_PROMPT : 0;
  $flags |= ($dVal->{flags} & 0x080000) ? Spreadsheet::Nifty::DataValidation::FLAG_SHOW_ERROR_PROMPT : 0;
  $validation->{flags} = $flags;

  my $formula1;
  if (defined($dVal->{formula1}) && defined($dVal->{formula1}->{tokenStream}) && length($dVal->{formula1}->{tokenStream}))
  {
    $formula1 = $formulaDecoder->decode($dVal->{formula1}->{tokenStream}, $dVal->{formula1}->{extraStream});
  }

  my $formula2;
  if (defined($dVal->{formula2}) && defined($dVal->{formula2}->{tokenStream}) && length($dVal->{formula2}->{tokenStream}))
  {
    $formula2 = $formulaDecoder->decode($dVal->{formula2}->{tokenStream}, $dVal->{formula2}->{extraStream});
  }

  if ($validation->{type} == Spreadsheet::Nifty::DataValidation::TYPE_LIST)
  {
    # In XLSB, we no longer use a flag to detect the contents of packed inline values.
    my $inline = ($formula1->getTokenCount() == 1) && ($formula1->getToken(0)->{type} == 0x17);
    $validation->{list} = $formula1->retrieveValidationList($inline, {workbook => $self->{workbook}, sheetIndex => $self->{sheetIndex}});
  }

  $validation->{formulas} = [ $formula1, $formula2 ];

  return Spreadsheet::Nifty::DataValidation->new($validation);
}

sub getDataValidations()
{
  my $self = shift();

  $self->readEpilogueIfNeeded();

  return [ map({ $self->transformValidation($_) } @{$self->{epilogue}->{dataValidations}->{validations} // []}) ];
}

sub getDataValidationsForRowCol($$)
{
  my $self = shift();
  my ($r, $c) = @_;

  $self->readEpilogueIfNeeded();

  (!defined($self->{epilogue}->{dataValidations})) && return undef;

  my $dataValidations = [];
  for my $dv (@{$self->{epilogue}->{dataValidations}})
  {
    my $matched = !!0;
    for my $ref (@{$dv->{refs}})
    {
      (($c < $ref->{minCol}) || ($c > $ref->{maxCol})) && next;
      (($r < $ref->{minRow}) || ($r > $ref->{maxRow})) && next;
      $matched = !!1;
      last;
    }
    (!$matched) && next;
    push(@{$dataValidations}, $self->transformValidation($dv));
  }

  return $dataValidations;
}

1;
