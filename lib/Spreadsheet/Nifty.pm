#!/usr/bin/perl -w
use warnings;
use strict;

use Spreadsheet::Nifty::DataValidation;

package Spreadsheet::Nifty;

# Data types
use constant
{
  TYPE_NULL => 0x0,
  TYPE_NUM  => 0x1,
  TYPE_STR  => 0x2,
  TYPE_BOOL => 0x3,
  TYPE_ERR  => 0x4,
  TYPE_DATE => 0x5,
};

# Maps type number to name
# NOTE: Don't use => here because it will stringify the LHS.
my $typeNames =
{
  TYPE_NULL , 'NULL',
  TYPE_NUM  , 'NUM',
  TYPE_STR  , 'STR',
  TYPE_BOOL , 'BOOL',
  TYPE_ERR  , 'ERR',
  TYPE_DATE , 'DATE',
};

# The numeric value corresponds to the return from the ERROR.TYPE() function.
my $errorNamesToNumbers =
{
  '#NULL!'  => 1,
  '#DIV/0!' => 2,
  '#VALUE!' => 3,
  '#REF!'   => 4,
  '#NAME?'  => 5,
  '#NUM!'   => 6,
  '#N/A'    => 7,
};

my $errorNumbersToNames;

my $readers =
[
  {name => 'XLS',  ext => qr#[.]xls$#i,     class => 'Spreadsheet::Nifty::XLS::FileReader'},
  {name => 'XLSX', ext => qr#[.]xls[xm]$#i, class => 'Spreadsheet::Nifty::XLSX::FileReader'},
  {name => 'XLSB', ext => qr#[.]xlsb$#i,    class => 'Spreadsheet::Nifty::XLSB::FileReader'},
  {name => 'ODS',  ext => qr#[.]ods$#i,     class => 'Spreadsheet::Nifty::ODS::FileReader'},
];

# === Class methods ===

sub typeName($)
{
  my $class = shift();
  my ($type) = @_;

  return $typeNames->{$type};
}

sub errorName($)
{
  my $class = shift();
  my ($err) = @_;

  # Lazily generate reverse mapping
  if (!defined($errorNumbersToNames))
  {
    $errorNumbersToNames = {};
    for my $k (keys(%{$errorNamesToNumbers}))
    {
      $errorNumbersToNames->{$errorNamesToNumbers->{$k}} = $k;
    }
  }

  my $name = $errorNumbersToNames->{$err};
  if (!defined($name))
  {
    return $err;  # Pass unknown errors through unchanged
  }

  return $name;
}

sub errorNumber($)
{
  my $class = shift();
  my ($name) = @_;

  return $errorNamesToNumbers->{$name};
}

# Given a filename, returns a FileReader object or undef if the file is unsupported.
sub reader($;$)
{
  my $class = shift();
  my ($filename, $opts) = @_;

  $opts //= {};

  for my $r (@{$readers})
  {
    ($filename !~ $r->{ext}) && next;

    my $readerPath = ($r->{class} =~ s#::#/#gr) . '.pm';
    require($readerPath);
    (!$r->{class}->isFileSupported($filename)) && next;

    my $reader = $r->{class}->new($opts);
    return $reader;
  }

  return undef;
}

1;
