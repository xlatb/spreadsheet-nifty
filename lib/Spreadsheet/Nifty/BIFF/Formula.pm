#!/usr/bin/perl -w
use warnings;
use strict;

package Spreadsheet::Nifty::BIFF::Formula;

use Spreadsheet::Nifty::Utils;
use Spreadsheet::Nifty::BIFF::FormulaTokens;

# === Class methods ===

sub new($$)
{
  my $class = shift();
  my ($version, $maxColCount, $maxRowCount) = @_;

  my $self = {};
  $self->{tokens} = [];
  $self->{version} = $version;
  $self->{maxColCount} = $maxColCount;
  $self->{maxRowCount} = $maxRowCount;

  bless($self, $class);
  return $self;
}

# === Instance methods ===

sub appendToken($)
{
  my $self = shift();
  my ($t) = @_;

  push(@{$self->{tokens}}, $t);

  return;
}

sub getTokenCount()
{
  my $self = shift();

  return scalar(@{$self->{tokens}});
}

sub getToken($)
{
  my $self = shift();
  my ($index) = @_;

  (($index < 0) || ($index >= scalar(@{$self->{tokens}}))) && die("getToken(): Index ${index} out of range");

  return $self->{tokens}->[$index];
}

sub unparseArrayLiteralElement($)
{
  my $self = shift();
  my ($e) = @_;

  my $t = $e->{t};
  if ($t == Spreadsheet::Nifty::TYPE_NULL)
  {
    return '';
  }
  elsif ($t == Spreadsheet::Nifty::TYPE_NUM)
  {
    return $e->{v};
  }
  elsif ($t == Spreadsheet::Nifty::TYPE_STR)
  {
    return "\"" . ($e->{v} =~ s/"/""/r) . "\"";
  }
  elsif ($t == Spreadsheet::Nifty::TYPE_BOOL)
  {
    return ($e->{v} ? 'TRUE' : 'FALSE');
  }
  elsif ($t == Spreadsheet::Nifty::TYPE_ERR)
  {
    return Spreadsheet::Nifty->errorName($Spreadsheet::Nifty::BIFF::Constants::errorMap->{$e->{v}});
  }

  ...;
}

# Context should be {sheetReader, row, col}
sub unparse($)
{
  my $self = shift();
  my ($context) = @_;

  my $tokens = $self->{tokens};

  my $stack = [];

  for my $t (@{$tokens})
  {
    #printf("Formula->unparse(): "); Spreadsheet::Nifty::BIFF::FormulaTokens::dumpToken($t);

    if ($t->{class} == Spreadsheet::Nifty::BIFF::FormulaTokens::TOKEN_CLASS_BASIC)  # Basic tokens
    {
      if ($t->{id} == 0x01)
      {
        # tExp - References a shared formula on the current sheet
        my $sheetReader = $context->{sheetReader};
        (!defined($sheetReader)) && die("Found reference to shared formula but context has no sheet reader");
        (!$sheetReader->can('getSharedFormula')) && die("Found reference to shared formula, but sheet reader does not resolve them");
        my $sharedFormula = $sheetReader->getSharedFormula($t->{exp}->{col}, $t->{exp}->{row});
        (!defined($sharedFormula)) && return undef;  # No such shared formula?

        my $colOffset = $context->{col} - $t->{exp}->{col};
        my $rowOffset = $context->{row} - $t->{exp}->{row};

        # Create a new context for the shared formula
        my $sharedContext = { %{$context} };
        $sharedContext->{col} = ($t->{exp}->{col} + $colOffset) % $self->{maxColCount};
        $sharedContext->{row} = ($t->{exp}->{row} + $rowOffset) % $self->{maxRowCount};

        # Recurse into shared formula
        return $sharedFormula->unparse($sharedContext);
      }
      elsif (($t->{id} >= 0x03) && ($t->{id} <= 0x11))
      {
        # Binary operators
        CORE::state $ops = ['+', '-', '*', '/', '^', '&', '<', '<=', '=', '>=', '>', '<>', ' ', ',', ':'];
        my $args = [ splice(@{$stack}, -2) ];
        my $str = $args->[0] . $ops->[$t->{id} - 0x03] . $args->[1];
        push(@{$stack}, $str);
      }
      elsif (($t->{id} >= 0x12) && ($t->{id} <= 0x13))
      {
        # Prefix unary operators
        CORE::state $ops = ['+', '-'];
        my $arg = pop(@{$stack});
        my $str = $ops->[$t->{id} - 0x12] . $arg;
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x14)
      {
        # tPercent - Postfix unary operator
        my $arg = pop(@{$stack});
        push(@{$stack}, "${arg}%");
      }
      elsif ($t->{id} == 0x15)
      {
        # tParen - Enclosing parentheses
        my $arg = pop(@{$stack});
        push(@{$stack}, "(${arg})");
      }
      elsif ($t->{id} == 0x16)
      {
        # tMissArg - Missing argument
        push(@{$stack}, '');
      }
      elsif ($t->{id} == 0x17)
      {
        # tStr - String literal
        my $str = "\"" . ($t->{str} =~ s/"/""/r) . "\"";
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x19)
      {
        # tAttr - Special attributes
        # TODO: tAttrSpace
        if ($t->{attr}->{flags} == 0x10)
        {
          # tAttrSum - Special-case encoding for SUM() with one argument
          my $arg = pop(@{$stack});
          push(@{$stack}, "SUM(${arg})");
        }
      }
      elsif ($t->{id} == 0x1D)
      {
        # tBool - Boolean literal
        push(@{$stack}, $t->{value} ? 'TRUE' : 'FALSE');
      }
      elsif (($t->{id} == 0x1E) || ($t->{id} == 0x1F))
      {
        # tInt - 16-bit unsigned integer literal
        # tNum - 64-bit IEEE float literal
        push(@{$stack}, "" . $t->{value});
      }
      else
      {
        die(sprintf("Unhandled basic token 0x%02X", $t->{id}));
      }
    }
    else  # Classified tokens
    {
      if ($t->{id} == 0x00)
      {
        # tArray - An array literal
        my $str = '{' . join(';', map({ join(',', map({ $self->unparseArrayLiteralElement($_) } @{$_})) } @{$t->{array}})) . '}';
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x01)
      {
        # tFunc - Function call with fixed number of args
        my $function = Spreadsheet::Nifty::BIFF::Functions::getFunctionById($t->{func}->{func});
        (!defined($function)) && die(sprintf("Unknown function 0x%02X", $t->{func}->{func}));

        (($function->{minArgs} < 0) || ($function->{minArgs} != $function->{maxArgs})) && die(sprintf("Function '%s' encoded without arg count", $function->{name}));
        my $argCount = $function->{minArgs};
        my $args = ($argCount > 0) ? [ splice(@{$stack}, -$argCount) ] : [];

        my $str = $function->{name} . '(' . join(',', @{$args}) . ')';
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x02)
      {
        # tFuncVar - Function call with variable number of args
        my $argCount = $t->{func}->{argCount};
        my $args = ($argCount > 0) ? [ splice(@{$stack}, -$argCount) ] : [];

        if ($t->{func}->{func} == 0xFF)
        {
          # Special case for user-defined or future function? First arg is tName with name of the function.
          my $name = shift(@{$args});
          $name =~ s#^_xlfn\.(?:_xlws\.)?##;  # Remove future function prefix
          my $str = $name . '(' . join(',', @{$args}) . ')';
          push(@{$stack}, $str);
        }
        else
        {
          # Built-in function with variable number of args
          my $function = Spreadsheet::Nifty::BIFF::Functions::getFunctionById($t->{func}->{func});
          (!defined($function)) && die(sprintf("Unknown function 0x%02X", $t->{func}->{func}));
          # TODO: Check arg count vs function maxArgs

          my $str = $function->{name} . '(' . join(',', @{$args}) . ')';
          push(@{$stack}, $str);
        }
      }
      elsif ($t->{id} == 0x03)
      {
        # tName - Reference to a defined name/label
        #printf("tName index %d\n", $t->{index});
        (!defined($context->{sheetReader})) && die("No sheet context while unparsing tName token");
        my $label = $context->{sheetReader}->{workbook}->getLabel($t->{index});
        push(@{$stack}, $label->{name});
      }
      elsif ($t->{id} == 0x04)
      {
        # tRef - 2d cell reference stored as absolute
        my $str = ((!$t->{ref}->{relCol}) ? '$' : '') . Spreadsheet::Nifty::Utils->colIndexToString($t->{ref}->{col}) . ((!$t->{ref}->{relRow}) ? '$' : '') . int($t->{ref}->{row} + 1);
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x05)
      {
        # tArea - 2d area reference stored as absolute
        my $minCol = $t->{ref}->{relMinCol} ? ($t->{ref}->{minCol} % $self->{maxColCount}) : $t->{ref}->{minCol};
        my $maxCol = $t->{ref}->{relMaxCol} ? ($t->{ref}->{maxCol} % $self->{maxColCount}) : $t->{ref}->{maxCol};
        my $minRow = $t->{ref}->{relMinRow} ? ($t->{ref}->{minRow} % $self->{maxRowCount}) : $t->{ref}->{minRow};
        my $maxRow = $t->{ref}->{relMaxRow} ? ($t->{ref}->{maxRow} % $self->{maxRowCount}) : $t->{ref}->{maxRow};
        #print main::Dumper($context->{col}, $context->{row}, $t, $minCol, $minRow, $maxCol, $maxRow);
        my $str = sprintf("%s%s%s%s:%s%s%s%s",
         $t->{ref}->{relMinCol} ? '' : '$',
         Spreadsheet::Nifty::Utils->colIndexToString($minCol),
         $t->{ref}->{relMinRow} ? '' : '$',
         int($minRow + 1),
         $t->{ref}->{relMaxCol} ? '' : '$',
         Spreadsheet::Nifty::Utils->colIndexToString($maxCol),
         $t->{ref}->{relMaxRow} ? '' : '$',
         int($maxRow + 1));
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x0C)
      {
        # tRefN - 2D cell reference stored as a relative offset
        my $col = $t->{ref}->{relCol} ? ($context->{col} + $t->{ref}->{col}) % $self->{maxColCount} : $t->{ref}->{col};
        my $row = $t->{ref}->{relRow} ? ($context->{row} + $t->{ref}->{row}) % $self->{maxRowCount} : $t->{ref}->{row};
        #print main::Dumper('tRefN', $context->{col}, $context->{row}, $t, $col, $row);

        my $str = ((!$t->{ref}->{relCol}) ? '$' : '') . Spreadsheet::Nifty::Utils->colIndexToString($col) . ((!$t->{ref}->{relRow}) ? '$' : '') . int($row + 1);
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x0D)
      {
        # tAreaN - 2D area reference stored as a relative offset
        my $minCol = $t->{ref}->{relMinCol} ? ($context->{col} + $t->{ref}->{minCol}) % $self->{maxColCount} : $t->{ref}->{minCol};
        my $maxCol = $t->{ref}->{relMaxCol} ? ($context->{col} + $t->{ref}->{maxCol}) % $self->{maxColCount} : $t->{ref}->{maxCol};
        my $minRow = $t->{ref}->{relMinRow} ? ($context->{row} + $t->{ref}->{minRow}) % $self->{maxRowCount} : $t->{ref}->{minRow};
        my $maxRow = $t->{ref}->{relMaxRow} ? ($context->{row} + $t->{ref}->{maxRow}) % $self->{maxRowCount} : $t->{ref}->{maxRow};
        #print main::Dumper($context->{col}, $context->{row}, $t, $minCol, $minRow, $maxCol, $maxRow);
        my $str = sprintf("%s%s%s%s:%s%s%s%s",
         $t->{ref}->{relMinCol} ? '' : '$',
         Spreadsheet::Nifty::Utils->colIndexToString($minCol),
         $t->{ref}->{relMinRow} ? '' : '$',
         int($minRow + 1),
         $t->{ref}->{relMaxCol} ? '' : '$',
         Spreadsheet::Nifty::Utils->colIndexToString($maxCol),
         $t->{ref}->{relMaxRow} ? '' : '$',
         int($maxRow + 1));
        push(@{$stack}, $str);
      }
      elsif ($t->{id} == 0x1A)
      {
        # tRef3d - 3d reference stored as absolute
        my $sheetReader = $context->{sheetReader};
        (!defined($sheetReader)) && die("Found reference to external sheet but context has no sheet reader");
        (!$sheetReader->can('getExternalSheetReference')) && die("Found reference to external sheet, but sheet reader does not resolve them");

        my $sheetRef = $sheetReader->getExternalSheetReference($t->{ref}->{sheetIndex});
        (!defined($sheetRef)) && die("Could not resolve external sheet reference");
        if ($sheetRef->{type} eq 'workbook-self')
        {
          my $sheetNames = $sheetReader->workbook()->getSheetNames();
          (($sheetRef->{minSheet} < 0) || ($sheetRef->{minSheet} >= scalar(@{$sheetNames}))) && die("Reference to external sheet starting sheet is out of range");
          (($sheetRef->{maxSheet} < 0) || ($sheetRef->{maxSheet} >= scalar(@{$sheetNames}))) && die("Reference to external sheet ending sheet is out of range");

          my $str = '';
          if ($sheetRef->{minSheet} == $sheetRef->{maxSheet})
          {
            $str = Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{minSheet}]) . '!';
          }
          else
          {
            $str = sprintf("%s:%s!",
             Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{minSheet}]),
             Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{maxSheet}]));
          }

          $str .= sprintf("%s%s%s%s",
           $t->{ref}->{relCol} ? '' : '$',
           Spreadsheet::Nifty::Utils->colIndexToString($t->{ref}->{col}),
           ((!$t->{ref}->{relRow}) ? '$' : ''),
           int($t->{ref}->{row} + 1));
          push(@{$stack}, $str);
        }
        else
        {
          ...;
        }
      }
      elsif ($t->{id} == 0x1B)
      {
        # tArea3d - 3d area reference
        my $sheetReader = $context->{sheetReader};
        (!defined($sheetReader)) && die("Found reference to external sheet but context has no sheet reader");
        (!$sheetReader->can('getExternalSheetReference')) && die("Found reference to external sheet, but sheet reader does not resolve them");

        my $sheetRef = $sheetReader->getExternalSheetReference($t->{ref}->{externIndex});
        (!defined($sheetRef)) && die("Could not resolve external sheet reference");
        if ($sheetRef->{type} eq 'workbook-self')
        {
          my $sheetNames = $sheetReader->workbook()->getSheetNames();
          (($sheetRef->{minSheet} < 0) || ($sheetRef->{minSheet} >= scalar(@{$sheetNames}))) && die("Reference to external sheet starting sheet is out of range");
          (($sheetRef->{maxSheet} < 0) || ($sheetRef->{maxSheet} >= scalar(@{$sheetNames}))) && die("Reference to external sheet ending sheet is out of range");

          my $str = '';
          if ($sheetRef->{minSheet} == $sheetRef->{maxSheet})
          {
            $str = Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{minSheet}]) . '!';
          }
          else
          {
            $str = sprintf("%s:%s!",
             Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{minSheet}]),
             Spreadsheet::Nifty::Utils->quoteSheetNameIfNeeded($sheetNames->[$sheetRef->{maxSheet}]));
          }

          my $minCol = $t->{ref}->{relMinCol} ? ($context->{col} + $t->{ref}->{minCol}) % $self->{maxColCount} : $t->{ref}->{minCol};
          my $maxCol = $t->{ref}->{relMaxCol} ? ($context->{col} + $t->{ref}->{maxCol}) % $self->{maxColCount} : $t->{ref}->{maxCol};
          my $minRow = $t->{ref}->{relMinRow} ? ($context->{row} + $t->{ref}->{minRow}) % $self->{maxRowCount} : $t->{ref}->{minRow};
          my $maxRow = $t->{ref}->{relMaxRow} ? ($context->{row} + $t->{ref}->{maxRow}) % $self->{maxRowCount} : $t->{ref}->{maxRow};

          $str .= sprintf("%s%s%s%s:%s%s%s%s",
          $t->{ref}->{relMinCol} ? '' : '$',
          Spreadsheet::Nifty::Utils->colIndexToString($minCol),
          $t->{ref}->{relMinRow} ? '' : '$',
          int($minRow + 1),
          $t->{ref}->{relMaxCol} ? '' : '$',
          Spreadsheet::Nifty::Utils->colIndexToString($maxCol),
          $t->{ref}->{relMaxRow} ? '' : '$',
          int($maxRow + 1));
          push(@{$stack}, $str);
        }
        else
        {
          ...;
        }
      }
      elsif ($t->{id} == 0x19)
      {
        # tNameX - Reference to an external defined name or label
        #printf("tNameX externIndex %d  nameIndex %d\n", $t->{externIndex}, $t->{nameIndex});
        (!defined($context->{sheetReader})) && die("No sheetReader context while unparsing tNameX token");
        my $ref = $context->{sheetReader}->getExternalSheetReference($t->{externIndex});
        ($ref->{type} ne 'addin') && die("Expected tNameX reference type 'addin', got '$ref->{type}'");
        ($t->{nameIndex} == 0) && die("Expected tNameX raw nameIndex >= 1");
        my $nameIndex = $t->{nameIndex} - 1;  # Find the real index. The stored index is 1-based.
        ($nameIndex >= scalar(@{$ref->{names}})) && die("tNameX cooked nameIndex $nameIndex is out of range.");
        my $name = $ref->{names}->[$nameIndex]->{name};
        push(@{$stack}, $name);
      }
      else
      {
        die(sprintf("Unhandled classified token: id 0x%02X", $t->{id}));
      }
    }

    #print main::Dumper('STACK', $stack);
  }

  my $stackLength = scalar(@{$stack});
  ($stackLength != 1) && die("unparseTokens(): Expected stack length 1, got $stackLength");

  return $stack->[0];
}

# Reads a range of cells from a given sheet and returns them as a flat list
#  of string values.
# By using ->openSheet(), we get an independent reader that won't disturb
#  the read position of the original reader.
sub gatherCellStringsForValidationList($$$$$$)
{
  my $self = shift();
  my ($file, $sheetIndex, $minRow, $maxRow, $minCol, $maxCol) = @_;

  my $sheet = $file->openSheet($sheetIndex);
  (!defined($sheet)) && return undef;  # Couldn't open sheet

  $sheet->seekRow($minRow);

  my $list = [];
  for (my $r = $minRow; $r <= $maxRow; $r++)
  {
    my $row = $sheet->readRow();
    (!defined($row)) && next;
    for (my $c = $minCol; $c <= $maxCol; $c++)
    {
      my $cell = $row->[$c];
      (defined($cell)) && ($cell->type() != Spreadsheet::Nifty::TYPE_NULL) && push(@{$list}, $cell->stringValue());
    }
  }

  return $list;
}

# Attempts to retrieve the list of valid cell values from a formula.
# If $inline is true, we handle the case of the values being packed into a
#  single tStr token.
# Context should be {workbook, sheetIndex}.
sub retrieveValidationList($$)
{
  my $self = shift();
  my ($inline, $context) = @_;

  my $tokenCount = scalar(@{$self->{tokens}});

  if ($tokenCount == 1)
  {
    my $tok = $self->{tokens}->[0];

    if ($tok->{class} == Spreadsheet::Nifty::BIFF::FormulaTokens::TOKEN_CLASS_BASIC)
    {
      if ($tok->{id} == 0x17)  # tStr token
      {
        if ($inline)
        {
          # The list is packed into a single tStr token, with a delimiter between elements
          my $delimiter = ($self->{version} == Spreadsheet::Nifty::BIFF::Constants::BIFF_V12) ? ',' : "\x00";
          return [ split($delimiter, $tok->{str}) ];
        }
        else
        {
          # Since the inline flag was not set, we take the entire string as one
          #  value. Not sure if this case comes up in practice. It might be
          #  worthwhile to split anyway in case of buggy writers?
          return [ $tok->{str} ];
        }
      }
    }
    else  # Classified token
    {
      if ($tok->{id} == 0x03)  # tName token
      {
        # The list is taken from the label's cell range
        my $label = $context->{workbook}->getLabel($tok->{index});
        (!defined($label->{formula})) && return undef;  # The label has no formula

        my $decoder = Spreadsheet::Nifty::BIFF::FormulaDecoder->new($self->{version});
        my $labelFormula = $decoder->decode($label->{formula}->{tokenStream}, $label->{formula}->{extraStream});
        return $labelFormula->retrieveValidationList(!!0, $context);  # Recurse
      }
      elsif ($tok->{id} == 0x1B)  # tArea3D token
      {
        # LibreOffice favours this token.
        # It's possible this is only written by LibreOffice and not Excel,
        #  although it's probably possible to get here via recursion from
        #  a tName token.
        my $sheetRef = $context->{workbook}->getExternalSheetReference($tok->{ref}->{externIndex});
        ($sheetRef->{externalLink}->{type} ne 'workbook-self') && return undef;  # Unhandled external reference type
        ($sheetRef->{externalSheet}->{minSheet} != $sheetRef->{externalSheet}->{maxSheet}) && return undef;  # Cross-sheet 3D reference? Let's not...
        return $self->gatherCellStringsForValidationList($context->{workbook}, $sheetRef->{externalSheet}->{minSheet}, $tok->{ref}->{minRow}, $tok->{ref}->{maxRow}, $tok->{ref}->{minCol}, $tok->{ref}->{maxCol});
      }
      elsif ($tok->{id} == 0x1A)  # tRef3d token
      {
        # LibreOffice favours this token for a single cell.
        return $self->gatherCellStringsForValidationList($context->{workbook}, $tok->{ref}->{sheetIndex}, $tok->{ref}->{row}, $tok->{ref}->{row}, $tok->{ref}->{col}, $tok->{ref}->{col});
      }
      elsif ($tok->{id} == 0x04)  # tRef token
      {
        # Excel favours this token for a single cell on the same sheet.
        return $self->gatherCellStringsForValidationList($context->{workbook}, $context->{sheetIndex}, $tok->{ref}->{row}, $tok->{ref}->{row}, $tok->{ref}->{col}, $tok->{ref}->{col});
      }
      elsif ($tok->{id} == 0x05)  # tArea token
      {
        # Excel favours this token for a range of cells on the same sheet.
        return $self->gatherCellStringsForValidationList($context->{workbook}, $context->{sheetIndex}, $tok->{ref}->{minRow}, $tok->{ref}->{maxRow}, $tok->{ref}->{minCol}, $tok->{ref}->{maxCol});
      }
    }
  }

  return undef;  # Couldn't retrieve the list
}

sub dump(;$)
{
  my $self = shift();
  my ($io) = @_;

  $io //= \*STDOUT;

  $io->printf("Formula with %d token(s):\n", scalar(@{$self->{tokens}}));

  for my $t (@{$self->{tokens}})
  {
    Spreadsheet::Nifty::BIFF::FormulaTokens::dumpToken($io, $t);
  }
}

1;
