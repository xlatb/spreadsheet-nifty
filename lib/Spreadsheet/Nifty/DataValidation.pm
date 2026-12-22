#!/usr/bin/perl -w
use warnings;
use strict;

use Scalar::Util qw();
use Storable qw();

package Spreadsheet::Nifty::DataValidation;

# Validation types (NOTE: These match XLS)
use constant
{
  TYPE_NONE    => 0x0,
  TYPE_INTEGER => 0x1,
  TYPE_NUMERIC => 0x2,
  TYPE_LIST    => 0x3,
  TYPE_DATE    => 0x4,
  TYPE_TIME    => 0x5,
  TYPE_TEXT    => 0x6,
  TYPE_FORMULA => 0x7,
};

# Error styles (NOTE: These match XLS)
use constant
{
  ERRSTYLE_STOP => 0x0,
  ERRSTYLE_WARN => 0x1,
  ERRSTYLE_INFO => 0x2,
};

# Validation operators (NOTE: These match XLS)
use constant
{
  OP_BETWEEN          => 0x0,
  OP_NOT_BETWEEN      => 0x1,
  OP_EQUALS           => 0x2,
  OP_NOT_EQUALS       => 0x3,
  OP_GREATER          => 0x4,
  OP_LESSER           => 0x5,
  OP_GREATER_OR_EQUAL => 0x6,
  OP_LESSER_OR_EQUAL  => 0x7,
};

# Flags (Need not match anything in particular)
use constant
{
  FLAG_ALLOW_BLANK       => 0x0001,
  FLAG_SHOW_COMBO_BOX    => 0x0002,
  FLAG_SHOW_INPUT_PROMPT => 0x0004,
  FLAG_SHOW_ERROR_PROMPT => 0x0008,
};

# === Class methods ===

sub new($)
{
  my $class = shift();
  my ($data) = @_;

  my $self = { %{$data} };
  bless($self, $class);

  return $self;
}

# === Instance methods ===

sub coversRowCol($$)
{
  my $self = shift();
  my ($row, $col) = @_;

  for my $ref ({$self->{refs}})
  {
    ($row < $ref->{minRow}) && next;
    ($row > $ref->{maxRow}) && next;
    ($col < $ref->{minCol}) && next;
    ($col > $ref->{maxCol}) && next;
    return !!1;
  }

  return !!0;
}

sub getList()
{
  my $self = shift();

  ($self->{type} != TYPE_LIST) && return undef;  # Not a list validation

  return $self->{list};
}

sub getFlags()
{
  my $self = shift();

  return $self->{flags};
}

1;
