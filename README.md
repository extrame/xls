# xls

[![GoDoc](https://godoc.org/github.com/extrame/xls?status.svg)](https://godoc.org/github.com/extrame/xls)

Pure Golang xls library writen by [Rongshu Tech (chinese)](http://www.rongshu.tech), based on libxls. 

Thanks for contributions from Tamás Gulácsi @tgulacsi, @flyin9.

# Maintenance status

A change in my job means I no longer work with spreadsheet files as often as before, which has made maintaining this library difficult. Thanks to AI, I'm picking the work up again: a new round of fixes for the long-standing issues and pull requests in this repository is on the way.

因作者工作变动，日常解析文件的工作变少，维护这个库变得困难。不过感谢 AI，最近会借助 AI 继续推动本库的修正。

# Basic Usage

* Use **Open** function for open file
* Use **OpenWithCloser** function for open file and use the return value closer for close file
* Use **OpenReader** function for open xls from a reader, you should close related file in your own code

* Follow the example in GoDoc