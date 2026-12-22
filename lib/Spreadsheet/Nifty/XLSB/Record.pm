#!/usr/bin/perl -w
use warnings;
use strict;

package Spreadsheet::Nifty::XLSB::Record;

use Spreadsheet::Nifty::XLSB::RecordTypes;

# === Class methods ===

sub new()
{
  my $class = shift();
  my ($type, $size, $data, $offset) = @_;

  my $self = {};
  $self->{type}   = $type;
  $self->{size}   = $size;
  $self->{data}   = $data;
  $self->{offset} = $offset;

  bless($self, $class);

  (length($self->{data}) != $self->{size}) && die("${class}->new(): Sanity check of payload size failed");

  return $self;
}

# === Instance methods ===

sub type()
{
  my $self = shift();

  return $self->{type};
}

sub size()
{
  my $self = shift();

  return $self->{size};
}

sub data()
{
  my $self = shift();

  return $self->{data};
}

sub offset()
{
  my $self = shift();

  return $self->{offset};
}

sub name()
{
  my $self = shift();

  return Spreadsheet::Nifty::XLSB::RecordTypes->name($self->{type});
}

1;
