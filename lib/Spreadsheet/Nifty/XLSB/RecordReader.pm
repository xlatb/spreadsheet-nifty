#!/usr/bin/perl -w
use warnings;
use strict;

package Spreadsheet::Nifty::XLSB::RecordReader;

use Spreadsheet::Nifty::XLSB::Record;

# === Class methods ===

sub new()
{
  my $class = shift();
  my ($reader) = @_;

  my $self = {};
  $self->{reader} = $reader;
  $self->{peek}   = undef;

  bless($self, $class);

  return $self;
}

# === Instance methods ===

# Bytes are stored low to high, with the high bit telling us whether the value continues.
sub readVariableInt($)
{
  my $self = shift();
  my ($maxsize) = @_;

  my $size = 0;
  my $v = 0;

  my $buf;

  while (1)
  {
    my $count = $self->{reader}->read($buf, 1);
    ($count == 0) && return undef;

    my $b = ord($buf);
    #printf("B: %02X v: %02X\n", $b, $v);
    $v |= (($b & 0x7F) << (7 * $size));
    ($b & 0x80) || return $v;

    $size++;
    (defined($maxsize)) && ($size == $maxsize) && return $v;
  }
}

sub readBytes($)
{
  my $self = shift();
  my ($size) = @_;

  my $buf;
  my $count = $self->{reader}->read($buf, $size);
  ($count < $size) && die("Short read");

  return $buf;
}

# Peek one record header ahead.
sub peek()
{
  my $self = shift();

  if (!defined($self->{peek}))
  {
    my $peek = {};
    $peek->{tell} = $self->{reader}->tell();
    $peek->{type} = $self->readVariableInt(2);
    $peek->{size} = $self->readVariableInt(4);

    $self->{peek} = $peek;
  }

  return { %{$self->{peek}} };
}

sub read()
{
  my $self = shift();

  my ($type, $size, $offset);

  if (defined($self->{peek}))
  {
    # We previously peeked at the next header, so just use those values
    $offset = $self->{peek}->{tell};
    $type   = $self->{peek}->{type};
    $size   = $self->{peek}->{size};
    $self->{peek} = undef;
  }
  else
  {
    $offset = $self->{reader}->tell();
    $type   = $self->readVariableInt(2);
    $size   = $self->readVariableInt(4);
  }

  (!defined($type)) && return undef;
  (!defined($size)) && return undef;

  my $data = $self->readBytes($size);
  (!defined($data)) && return undef;

  return Spreadsheet::Nifty::XLSB::Record->new($type, $size, $data, $offset);
}

sub rewind()
{
  my $self = shift();

  $self->{reader}->rewind();

  $self->{peek} = undef;

  return;
}

sub tell()
{
  my $self = shift();

  if (defined($self->{peek}))
  {
    # We previously peeked at the next header, so return the pre-peek location
    return $self->{peek}->{tell};
  }

  return $self->{reader}->tell();
}

sub seek($)
{
  my $self = shift();
  my ($offset) = @_;

  $self->{reader}->rewind();

  # Read in 64KiB chunks
  use constant MAX_CHUNK_SIZE => 65536;

  my $remaining = $offset;
  while ($remaining > 0)
  {
    my $buf;
    my $chunkSize = ($remaining >= MAX_CHUNK_SIZE) ? MAX_CHUNK_SIZE : $remaining;
    my $count = $self->{reader}->read($buf, $chunkSize);
    (!defined($count)) && die("RecordReader->seek(): Error reading chunk: $!");
    ($count == 0) && die("RecordReader->seek(): Unexpected EOF");

    $remaining -= $count;
  }

  $self->{peek} = undef;

  return;
}

1;
