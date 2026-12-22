#!/usr/bin/perl -w
use warnings;
use strict;

package Spreadsheet::Nifty::XLSB::Decode;

use Spreadsheet::Nifty::Utils;
use Spreadsheet::Nifty::StructDecoder;

use Encode qw();

sub decoder()
{
  my $class = shift();

  my $decoder = StructDecoder->new(@_);
  $decoder->registerType('LPWideString', \&decodeLPWideString);
  $decoder->registerType('XLWideString', \&decodeXLWideString);
  $decoder->registerType('XLNullableWideString', \&decodeXLNullableWideString);
  $decoder->registerType('ParsedFormula', \&decodeParsedFormula);
  $decoder->registerType('BrtColor', \&decodeBrtColor);
  $decoder->registerType('BrtXF', \&decodeBrtXF);
  $decoder->registerType('Blxf', \&decodeBlxf);
  $decoder->registerType('UncheckedSqRfx', \&decodeUncheckedSqRfx);
  return $decoder;
}

# === Single-field decoders ===

sub decodeLPWideString()
{
  my $decoder = shift();

  my $size = $decoder->decodeField('u16');
  my $payload = $decoder->getBytes($size * 2);

  my $str = Encode::decode('UTF-16LE', $payload);
  return $str;
}

sub decodeXLWideString()
{
  my $decoder = shift();

  my $size = unpack('V', $decoder->getBytes(4));
  my $payload = $decoder->getBytes($size * 2);

  my $str = Encode::decode('UTF-16LE', $payload);
  return $str;
}

sub decodeXLNullableWideString()
{
  my $decoder = shift();

  my $size = unpack('V', $decoder->getBytes(4));
  ($size == 0xFFFFFFFF) && return undef;  # Null string

  my $payload = $decoder->getBytes($size * 2);

  my $str = Encode::decode('UTF-16LE', $payload);
  return $str;
}

# Handles CellParsedFormula, SharedParsedFormula, and DVParsedFormula.
sub decodeParsedFormula($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['tokenStreamSize:u32', 'tokenStream:bytes[tokenStreamSize]', 'extraSize:u32', 'extraStream:bytes[extraSize]']);
}

# Handles FRTParsedFormula
sub decodeFRTParsedFormula($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['tokenStreamSize:u32', 'extraSize:u32', 'tokenStream:bytes[tokenStreamSize]', 'extraStream:bytes[extraSize]']);
}

sub decodeBrtColor($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['type:u8', 'index:u8', 'tint:i16', 'red:u8', 'green:u8', 'blue:u8', 'alpha:u8']);
}

sub decodeBrtXF($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['parentStyle:u16', 'numberFormatId:u16', 'fontId:u16', 'fillId:u16', 'borderId:u16', 'textRotation:u8', 'indent:u8', 'flags:u32']);
}

sub decodeBlxf($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['type:u8', ':u8', 'color:BrtColor']);
}

# Zero or more 2D references.
# The count can also be negative, which signifies a null state.
sub decodeUncheckedSqRfx($)
{
  my $decoder = shift();

  my $count = $decoder->decodeField('i32');
  ($count < 0) && return undef;

  my $refs = [];
  for (my $i = 0; $i < $count; $i++)
  {
    my $ref = $decoder->decodeHash(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32']);
    push(@{$refs}, $ref);
  }

  return $refs;
}

# Decode a 'future record type' header. This is not directly related to the
#  BrtFRTBegin/BrtFRTEnd records, although you'd normally find records using
#  this header inside a section demarcated by those records.
# This seems to be a scheme whereby some common fields that require rewriting
#  when cells move around are moved into the header, so that older software
#  that does not need to understand the records can still rewrite them.
sub decodeFRTHeader($)
{
  my $decoder = shift();

  my $head = {};

  my $flags = $decoder->decodeField('u32');

  # FRTRefs, an array of separate rectangular ranges, each with its own flags
  if ($flags & 0x01)
  {
    my $count = $decoder->decodeField('u32');
    my $refs = $decoder->decodeArray(['flags:u32', 'minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32'], $count);
    $head->{refs} = $refs;
  }

  # FRTSqrefs, an array of sequences of rectangular ranges treated as a union,
  #  each one sharing a single flags field
  if ($flags & 0x02)
  {
    my $sequenceCount = $decoder->decodeField('u32');
    my $sqRefs = [];
    for (my $i = 0; $i < $sequenceCount; $i++)
    {
      my $sqRef = $decoder->decodeHash(['flags:u32']);
      my $refs = [];
      my $count = $decoder->decodeField('u32');
      $sqRef->{refs} = $decoder->decodeArray(['minRow:u32', 'maxRow:u32', 'minCol:u32', 'maxCol:u32'], $count);
      push(@{$sqRefs}, $sqRef);
    }
    $head->{sqrefs} = $sqRefs;
  }

  # FRTFormulas, an array of formulas
  if ($flags & 0x04)
  {
    my $count = $decoder->decodeField('u32');
    my $formulas = [];
    for (my $i = 0; $i < $count; $i++)
    {
      $decoder->getBytes(4);  # Unused
      my $formula = decodeFRTParsedFormula($decoder);
      push(@{$formulas}, $formula);
    }
    $head->{formulas} = $formulas;
  }

  # FRTRelID - A relationship id string
  if ($flags & 0x08)
  {
    $head->{relId} = $decoder->decodeField('LPWideString');
  }

  return $head;
}

sub decodeBeginDVals($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['flags:u16', 'promptX:u32', 'promptY:u32', ':u32', 'dvCount:u32']);
}

sub decodeDVal($)
{
  my $decoder = shift();

  return $decoder->decodeHash(['flags:u32', 'ref:UncheckedSqRfx', 'errorTitle:XLNullableWideString', 'errorText:XLNullableWideString', 'promptTitle:XLNullableWideString', 'promptText:XLNullableWideString', 'formula1:ParsedFormula', 'formula2:ParsedFormula']);
}

sub decodeBeginDVals14($)
{
  my $decoder = shift();

  return $decoder->decodeHash([':u32', 'flags:u16', 'promptX:u32', 'promptY:u32', ':u32', 'dvCount:u32']);
}

sub decodeDVal14($)
{
  my $decoder = shift();

  my $frtHead = decodeFRTHeader($decoder);

  my $dVal14 = {};
  $dVal14->{formula1} = $frtHead->{formulas}->[0];
  $dVal14->{formula2} = $frtHead->{formulas}->[1];
  $dVal14->{refs}     = $frtHead->{sqrefs}->[0]->{refs};  # Only one is allowed
  $dVal14->{flags}    = $decoder->decodeField('u32');
  for my $k (qw(errorTitle errorText promptTitle promptText))
  {
    $dVal14->{$k} = $decoder->decodeField('XLNullableWideString');
  }

  return $dVal14;
}

1;
