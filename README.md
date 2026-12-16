# xls

[![GoDoc](https://godoc.org/github.com/extrame/xls?status.svg)](https://godoc.org/github.com/extrame/xls)

Pure Golang xls library writen by [Rongshu Tech (chinese)](http://www.rongshu.tech), based on libxls. 

Thanks for contributions from Tamás Gulácsi @tgulacsi, @flyin9.

# Maintenance status

A change in my job means I no longer work with spreadsheet files as often as before, which has made maintaining this library difficult. Thanks to AI, I'm picking the work up again: a new round of fixes for the long-standing issues and pull requests in this repository is on the way.

# Known limitations

* Built-in number format ids 27-36 and 50-58 are locale dependent date and time formats. A BIFF file stores only the id, not the pattern, so the pattern is decided by the regional settings of the application that wrote the file. These cells are rendered as a neutral `yyyy/m/d` date instead of a region specific one. Per-cell formats (ids 164 and above) are rendered exactly.

# Basic Usage

* Use **Open** function for open file
* Use **OpenWithCloser** function for open file and use the return value closer for close file
* Use **OpenReader** function for open xls from a reader, you should close related file in your own code

* Follow the example in GoDoc