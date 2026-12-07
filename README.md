# Endless Sky data format utilities

A simple script that can read and write [Endless Sky data format](https://github.com/endless-sky/endless-sky/wiki/DataFormat). May not be fully compatible with input files formatted in unusual ways even if they would still fit within the requirements of the specification, but should work with the official data and saves produced by the game. The program is written in VBScript, which means you don't need any additional dependencies to run it on Windows. On Wine, you need to install a working ADODB.Stream implementation, because the built-in one doesn't support file I/O.

## Usage

The script has two main functionalities:
```vbscript
Function ESDataRead(filename)
```
and
```vbscript
Sub ESDataWrite(data, filename)
```
The custom data type returned by `ESDataRead` and accepted by `ESDataWrite` is a `DynArray` of `DataNode`s. You can see the type definitions at the top of the script.
