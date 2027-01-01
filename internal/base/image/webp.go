// Copyright 2026-2027 肖其顿 (XIAO QI DUN)
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
// http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

package image

import (
	"context"
	"encoding/binary"
	"fmt"
	stdimg "image"
	"math"
)

// WebP无损VP8L变换类型、预测模式及有损VP8帧内预测模式常量
const (
	vp8lTransformPredictor = 0
	vp8lTransformColor     = 1
	vp8lTransformSubGreen  = 2
	vp8lTransformPalette   = 3
	vp8lNumLiteralCodes    = 256
	vp8lNumLengthCodes     = 24
	vp8lNumDistanceCodes   = 40
	vp8DCPred              = 0
	vp8VPred               = 1
	vp8HPred               = 2
	vp8TMPred              = 3
	vp8BPred               = 4
	vp8BDC                 = 0
	vp8BTM                 = 1
	vp8BVE                 = 2
	vp8BHE                 = 3
	vp8BLD                 = 4
	vp8BRD                 = 5
	vp8BVR                 = 6
	vp8BVL                 = 7
	vp8BHD                 = 8
	vp8BHU                 = 9
	vp8CosPi8Sqrt2Minus1   = 20091
	vp8SinPi8Sqrt2         = 35468
)

// VP8L与VP8规范固定查找表与概率表
var (
	vp8lCodeLengthOrder = [19]int{
		17, 18, 0, 1, 2, 3, 4, 5, 16, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15,
	}
	vp8lDistMap = [120][2]int8{
		{0, 1}, {1, 0}, {1, 1}, {-1, 1}, {0, 2}, {2, 0}, {1, 2}, {-1, 2},
		{2, 1}, {-2, 1}, {2, 2}, {-2, 2}, {0, 3}, {3, 0}, {1, 3}, {-1, 3},
		{3, 1}, {-3, 1}, {2, 3}, {-2, 3}, {3, 2}, {-3, 2}, {0, 4}, {4, 0},
		{1, 4}, {-1, 4}, {4, 1}, {-4, 1}, {3, 3}, {-3, 3}, {2, 4}, {-2, 4},
		{4, 2}, {-4, 2}, {0, 5}, {3, 4}, {-3, 4}, {4, 3}, {-4, 3}, {5, 0},
		{1, 5}, {-1, 5}, {5, 1}, {-5, 1}, {2, 5}, {-2, 5}, {5, 2}, {-5, 2},
		{4, 4}, {-4, 4}, {3, 5}, {-3, 5}, {5, 3}, {-5, 3}, {0, 6}, {6, 0},
		{1, 6}, {-1, 6}, {6, 1}, {-6, 1}, {2, 6}, {-2, 6}, {6, 2}, {-6, 2},
		{4, 5}, {-4, 5}, {5, 4}, {-5, 4}, {3, 6}, {-3, 6}, {6, 3}, {-6, 3},
		{0, 7}, {7, 0}, {1, 7}, {-1, 7}, {5, 5}, {-5, 5}, {7, 1}, {-7, 1},
		{4, 6}, {-4, 6}, {6, 4}, {-6, 4}, {2, 7}, {-2, 7}, {7, 2}, {-7, 2},
		{3, 7}, {-3, 7}, {7, 3}, {-7, 3}, {5, 6}, {-5, 6}, {6, 5}, {-6, 5},
		{8, 0}, {4, 7}, {-4, 7}, {7, 4}, {-7, 4}, {8, 1}, {8, 2}, {6, 6},
		{-6, 6}, {8, 3}, {5, 7}, {-5, 7}, {7, 5}, {-7, 5}, {8, 4}, {6, 7},
		{-6, 7}, {7, 6}, {-7, 6}, {8, 5}, {7, 7}, {-7, 7}, {8, 6}, {8, 7},
	}
	vp8DCQLookup = [128]int32{
		4, 5, 6, 7, 8, 9, 10, 10, 11, 12, 13, 14, 15, 16, 17, 17,
		18, 19, 20, 20, 21, 21, 22, 22, 23, 23, 24, 25, 25, 26, 27, 28,
		29, 30, 31, 32, 33, 34, 35, 36, 37, 37, 38, 39, 40, 41, 42, 43,
		44, 45, 46, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57, 58,
		59, 60, 61, 62, 63, 64, 65, 66, 67, 68, 69, 70, 71, 72, 73, 74,
		75, 76, 76, 77, 78, 79, 80, 81, 82, 83, 84, 85, 86, 87, 88, 89,
		91, 93, 95, 96, 98, 100, 101, 102, 104, 106, 108, 110, 112, 114, 116, 118,
		122, 124, 126, 128, 130, 132, 134, 136, 138, 140, 143, 145, 148, 151, 154, 157,
	}
	vp8ACQLookup = [128]int32{
		4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19,
		20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35,
		36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51,
		52, 53, 54, 55, 56, 57, 58, 60, 62, 64, 66, 68, 70, 72, 74, 76,
		78, 80, 82, 84, 86, 88, 90, 92, 94, 96, 98, 100, 102, 104, 106, 108,
		110, 112, 114, 116, 119, 122, 125, 128, 131, 134, 137, 140, 143, 146, 149, 152,
		155, 158, 161, 164, 167, 170, 173, 177, 181, 185, 189, 193, 197, 201, 205, 209,
		213, 217, 221, 225, 229, 234, 239, 245, 249, 254, 259, 264, 269, 274, 279, 284,
	}
	vp8Zigzag        = [16]int{0, 1, 4, 8, 5, 2, 3, 6, 9, 12, 13, 10, 7, 11, 14, 15}
	vp8Bands         = [16]int{0, 1, 2, 3, 6, 4, 5, 6, 6, 6, 6, 6, 6, 6, 6, 7}
	vp8KFYModeTree   = [8]int8{-vp8BPred, 2, 4, 6, -vp8DCPred, -vp8VPred, -vp8HPred, -vp8TMPred}
	vp8KFYModeProbs  = [4]uint8{145, 156, 163, 128}
	vp8UVModeTree    = [6]int8{-vp8DCPred, 2, -vp8VPred, 4, -vp8HPred, -vp8TMPred}
	vp8KFUVModeProbs = [3]uint8{142, 114, 183}
	vp8BModeTree     = [18]int8{-0, 2, -1, 4, -2, 6, 8, 12, -3, 10, -4, -5, -6, 14, -7, 16, -8, -9}
	vp8CoeffTree     = [22]int8{-0, 2, -1, 4, -2, 6, 8, 12, -3, 10, -4, -5, 14, 18, -6, 16, -7, -8, -9, 20, -10, -11}
	vp8CatBase       = [6]int32{5, 7, 11, 19, 35, 67}
	vp8CatProbs      = [6][]uint8{
		{159},
		{165, 145},
		{173, 148, 140},
		{176, 155, 140, 135},
		{180, 157, 141, 134, 130},
		{254, 254, 243, 230, 196, 177, 153, 140, 133, 130, 129},
	}
	vp8KFBModeProbs = [10][10][9]uint8{
		{
			{231, 120, 48, 89, 115, 113, 120, 152, 112}, {152, 179, 64, 126, 170, 118, 46, 70, 95},
			{175, 69, 143, 80, 85, 82, 72, 155, 103}, {56, 58, 10, 171, 218, 189, 17, 13, 152},
			{144, 71, 10, 38, 171, 213, 144, 34, 26}, {114, 26, 17, 163, 44, 195, 21, 10, 173},
			{121, 24, 80, 195, 26, 62, 44, 64, 85}, {170, 46, 55, 19, 136, 160, 33, 206, 71},
			{63, 20, 8, 114, 114, 208, 12, 9, 226}, {81, 40, 11, 96, 182, 84, 29, 16, 36},
		},
		{
			{134, 183, 89, 137, 98, 101, 106, 165, 148}, {72, 187, 100, 130, 157, 111, 32, 75, 80},
			{66, 102, 167, 99, 74, 62, 40, 234, 128}, {41, 53, 9, 178, 241, 141, 26, 8, 107},
			{104, 79, 12, 27, 217, 255, 87, 17, 7}, {74, 43, 26, 146, 73, 166, 49, 23, 157},
			{65, 38, 105, 160, 51, 52, 31, 115, 128}, {87, 68, 71, 44, 114, 51, 15, 186, 23},
			{47, 41, 14, 110, 182, 183, 21, 17, 194}, {66, 45, 25, 102, 197, 189, 23, 18, 22},
		},
		{
			{88, 88, 147, 150, 42, 46, 45, 196, 205}, {43, 97, 183, 117, 85, 38, 35, 179, 61},
			{39, 53, 200, 87, 26, 21, 43, 232, 171}, {56, 34, 51, 104, 114, 102, 29, 93, 77},
			{107, 54, 32, 26, 51, 1, 81, 43, 31}, {39, 28, 85, 171, 58, 165, 90, 98, 64},
			{34, 22, 116, 206, 23, 34, 43, 166, 73}, {68, 25, 106, 22, 64, 171, 36, 225, 114},
			{34, 19, 21, 102, 132, 188, 16, 76, 124}, {62, 18, 78, 95, 85, 57, 50, 48, 51},
		},
		{
			{193, 101, 35, 159, 215, 111, 89, 46, 111}, {60, 148, 31, 172, 219, 228, 21, 18, 111},
			{112, 113, 77, 85, 179, 255, 38, 120, 114}, {40, 42, 1, 196, 245, 209, 10, 25, 109},
			{100, 80, 8, 43, 154, 1, 51, 26, 71}, {88, 43, 29, 140, 166, 213, 37, 43, 154},
			{61, 63, 30, 155, 67, 45, 68, 1, 209}, {142, 78, 78, 16, 255, 128, 34, 197, 171},
			{41, 40, 5, 102, 211, 183, 4, 1, 221}, {51, 50, 17, 168, 209, 192, 23, 25, 82},
		},
		{
			{125, 98, 42, 88, 104, 85, 117, 175, 82}, {95, 84, 53, 89, 128, 100, 113, 101, 45},
			{75, 79, 123, 47, 51, 128, 81, 171, 1}, {57, 17, 5, 71, 102, 57, 53, 41, 49},
			{115, 21, 2, 10, 102, 255, 166, 23, 6}, {38, 33, 13, 121, 57, 73, 26, 1, 85},
			{41, 10, 67, 138, 77, 110, 90, 47, 114}, {101, 29, 16, 10, 85, 128, 101, 196, 26},
			{57, 18, 10, 102, 102, 213, 34, 20, 43}, {117, 20, 15, 36, 163, 128, 68, 1, 26},
		},
		{
			{138, 31, 36, 171, 27, 166, 38, 44, 229}, {67, 87, 58, 169, 82, 115, 26, 59, 179},
			{63, 59, 90, 180, 59, 166, 93, 73, 154}, {40, 40, 21, 116, 143, 209, 34, 39, 175},
			{57, 46, 22, 24, 128, 1, 54, 17, 37}, {47, 15, 16, 183, 34, 223, 49, 45, 183},
			{46, 17, 33, 183, 6, 98, 15, 32, 183}, {65, 32, 73, 115, 28, 128, 23, 128, 205},
			{40, 3, 9, 115, 51, 192, 18, 6, 223}, {87, 37, 9, 115, 59, 77, 64, 21, 47},
		},
		{
			{104, 55, 44, 218, 9, 54, 53, 130, 226}, {64, 90, 70, 205, 40, 41, 23, 26, 57},
			{54, 57, 112, 184, 5, 41, 38, 166, 213}, {30, 34, 26, 133, 152, 116, 10, 32, 134},
			{75, 32, 12, 51, 192, 255, 160, 43, 51}, {39, 19, 53, 221, 26, 114, 32, 73, 255},
			{31, 9, 65, 234, 2, 15, 1, 118, 73}, {88, 31, 35, 67, 102, 85, 55, 186, 85},
			{56, 21, 23, 111, 59, 205, 45, 37, 192}, {55, 38, 70, 124, 73, 102, 1, 34, 98},
		},
		{
			{102, 61, 71, 37, 34, 53, 31, 243, 192}, {69, 60, 71, 38, 73, 119, 28, 222, 37},
			{68, 45, 128, 34, 1, 47, 11, 245, 171}, {62, 17, 19, 70, 146, 85, 55, 62, 70},
			{75, 15, 9, 9, 64, 255, 184, 119, 16}, {37, 43, 37, 154, 100, 163, 85, 160, 1},
			{63, 9, 92, 136, 28, 64, 32, 201, 85}, {86, 6, 28, 5, 64, 255, 25, 248, 1},
			{56, 8, 17, 132, 137, 255, 55, 116, 128}, {58, 15, 20, 82, 135, 57, 26, 121, 40},
		},
		{
			{164, 50, 31, 137, 154, 133, 25, 35, 218}, {51, 103, 44, 131, 131, 123, 31, 6, 158},
			{86, 40, 64, 135, 148, 224, 45, 183, 128}, {22, 26, 17, 131, 240, 154, 14, 1, 209},
			{83, 12, 13, 54, 192, 255, 68, 47, 28}, {45, 16, 21, 91, 64, 222, 7, 1, 197},
			{56, 21, 39, 155, 60, 138, 23, 102, 213}, {85, 26, 85, 85, 128, 128, 32, 146, 171},
			{18, 11, 7, 63, 144, 171, 4, 4, 246}, {35, 27, 10, 146, 174, 171, 12, 26, 128},
		},
		{
			{190, 80, 35, 99, 180, 80, 126, 54, 45}, {85, 126, 47, 87, 176, 51, 41, 20, 32},
			{101, 75, 128, 139, 118, 146, 116, 128, 85}, {56, 41, 15, 176, 236, 85, 37, 9, 62},
			{146, 36, 19, 30, 171, 1, 97, 26, 19}, {71, 30, 17, 119, 118, 255, 17, 18, 138},
			{101, 38, 60, 138, 55, 70, 43, 26, 142}, {138, 45, 61, 62, 219, 1, 81, 188, 64},
			{32, 41, 20, 117, 151, 142, 20, 21, 163}, {112, 19, 12, 61, 195, 128, 48, 4, 24},
		},
	}
	vp8CoeffUpdateProbs = [4][8][3][11]uint8{
		{
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{176, 246, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {223, 241, 252, 255, 255, 255, 255, 255, 255, 255, 255}, {249, 253, 253, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 244, 252, 255, 255, 255, 255, 255, 255, 255, 255}, {234, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {253, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 246, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {239, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 254, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 248, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {251, 255, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {251, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 254, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 253, 255, 254, 255, 255, 255, 255, 255, 255}, {250, 255, 254, 255, 254, 255, 255, 255, 255, 255, 255}, {254, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
		},
		{
			{{217, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {225, 252, 241, 253, 255, 255, 254, 255, 255, 255, 255}, {234, 250, 241, 250, 253, 255, 253, 254, 255, 255, 255}},
			{{255, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {223, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {238, 253, 254, 254, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 248, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {249, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 253, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {247, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {252, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {253, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {250, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
		},
		{
			{{186, 251, 250, 255, 255, 255, 255, 255, 255, 255, 255}, {234, 251, 244, 254, 255, 255, 255, 255, 255, 255, 255}, {251, 251, 243, 253, 254, 255, 254, 255, 255, 255, 255}},
			{{255, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {236, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {251, 253, 253, 254, 254, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 254, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
		},
		{
			{{248, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {250, 254, 252, 254, 255, 255, 255, 255, 255, 255, 255}, {248, 254, 249, 253, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 253, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {246, 253, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {252, 254, 251, 254, 254, 255, 255, 255, 255, 255, 255}},
			{{255, 254, 252, 255, 255, 255, 255, 255, 255, 255, 255}, {248, 254, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {253, 255, 254, 254, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 251, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {245, 251, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {253, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 251, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {252, 253, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 254, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 252, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {249, 255, 254, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 254, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 253, 255, 255, 255, 255, 255, 255, 255, 255}, {250, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
			{{255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {254, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}, {255, 255, 255, 255, 255, 255, 255, 255, 255, 255, 255}},
		},
	}
	vp8DefaultCoeffProbs = [4][8][3][11]uint8{
		{
			{{128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}, {128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}, {128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}},
			{{253, 136, 254, 255, 228, 219, 128, 128, 128, 128, 128}, {189, 129, 242, 255, 227, 213, 255, 219, 128, 128, 128}, {106, 126, 227, 252, 214, 209, 255, 255, 128, 128, 128}},
			{{1, 98, 248, 255, 236, 226, 255, 255, 128, 128, 128}, {181, 133, 238, 254, 221, 234, 255, 154, 128, 128, 128}, {78, 134, 202, 247, 198, 180, 255, 219, 128, 128, 128}},
			{{1, 185, 249, 255, 243, 255, 128, 128, 128, 128, 128}, {184, 150, 247, 255, 236, 224, 128, 128, 128, 128, 128}, {77, 110, 216, 255, 236, 230, 128, 128, 128, 128, 128}},
			{{1, 101, 251, 255, 241, 255, 128, 128, 128, 128, 128}, {170, 139, 241, 252, 236, 209, 255, 255, 128, 128, 128}, {37, 116, 196, 243, 228, 255, 255, 255, 128, 128, 128}},
			{{1, 204, 254, 255, 245, 255, 128, 128, 128, 128, 128}, {207, 160, 250, 255, 238, 128, 128, 128, 128, 128, 128}, {102, 103, 231, 255, 211, 171, 128, 128, 128, 128, 128}},
			{{1, 152, 252, 255, 240, 255, 128, 128, 128, 128, 128}, {177, 135, 243, 255, 234, 225, 128, 128, 128, 128, 128}, {80, 129, 211, 255, 194, 224, 128, 128, 128, 128, 128}},
			{{1, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {246, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {255, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}},
		},
		{
			{{198, 35, 237, 223, 193, 187, 162, 160, 145, 155, 62}, {131, 45, 198, 221, 172, 176, 220, 157, 252, 221, 1}, {68, 47, 146, 208, 149, 167, 221, 162, 255, 223, 128}},
			{{1, 149, 241, 255, 221, 224, 255, 255, 128, 128, 128}, {184, 141, 234, 253, 222, 220, 255, 199, 128, 128, 128}, {81, 99, 181, 242, 176, 190, 249, 202, 255, 255, 128}},
			{{1, 129, 232, 253, 214, 197, 242, 196, 255, 255, 128}, {99, 121, 210, 250, 201, 198, 255, 202, 128, 128, 128}, {23, 91, 163, 242, 170, 187, 247, 210, 255, 255, 128}},
			{{1, 200, 246, 255, 234, 255, 128, 128, 128, 128, 128}, {109, 178, 241, 255, 231, 245, 255, 255, 128, 128, 128}, {44, 130, 201, 253, 205, 192, 255, 255, 128, 128, 128}},
			{{1, 132, 239, 251, 219, 209, 255, 165, 128, 128, 128}, {94, 136, 225, 251, 218, 190, 255, 255, 128, 128, 128}, {22, 100, 174, 245, 186, 161, 255, 199, 128, 128, 128}},
			{{1, 182, 249, 255, 232, 235, 128, 128, 128, 128, 128}, {124, 143, 241, 255, 227, 234, 128, 128, 128, 128, 128}, {35, 77, 181, 251, 193, 211, 255, 205, 128, 128, 128}},
			{{1, 157, 247, 255, 236, 231, 255, 255, 128, 128, 128}, {121, 141, 235, 255, 225, 227, 255, 255, 128, 128, 128}, {45, 99, 188, 251, 195, 217, 255, 224, 128, 128, 128}},
			{{1, 1, 251, 255, 213, 255, 128, 128, 128, 128, 128}, {203, 1, 248, 255, 255, 128, 128, 128, 128, 128, 128}, {137, 1, 177, 255, 224, 255, 128, 128, 128, 128, 128}},
		},
		{
			{{253, 9, 248, 251, 207, 208, 255, 192, 128, 128, 128}, {175, 13, 224, 243, 193, 185, 249, 198, 255, 255, 128}, {73, 17, 171, 221, 161, 179, 236, 167, 255, 234, 128}},
			{{1, 95, 247, 253, 212, 183, 255, 255, 128, 128, 128}, {239, 90, 244, 250, 211, 209, 255, 255, 128, 128, 128}, {155, 77, 195, 248, 188, 195, 255, 255, 128, 128, 128}},
			{{1, 24, 239, 251, 218, 219, 255, 205, 128, 128, 128}, {201, 51, 219, 255, 196, 186, 128, 128, 128, 128, 128}, {69, 46, 190, 239, 201, 218, 255, 228, 128, 128, 128}},
			{{1, 191, 251, 255, 255, 128, 128, 128, 128, 128, 128}, {223, 165, 249, 255, 213, 255, 128, 128, 128, 128, 128}, {141, 124, 248, 255, 255, 128, 128, 128, 128, 128, 128}},
			{{1, 16, 248, 255, 255, 128, 128, 128, 128, 128, 128}, {190, 36, 230, 255, 236, 255, 128, 128, 128, 128, 128}, {149, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}},
			{{1, 226, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {247, 192, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {240, 128, 255, 128, 128, 128, 128, 128, 128, 128, 128}},
			{{1, 134, 252, 255, 255, 128, 128, 128, 128, 128, 128}, {213, 62, 250, 255, 255, 128, 128, 128, 128, 128, 128}, {55, 93, 255, 128, 128, 128, 128, 128, 128, 128, 128}},
			{{128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}, {128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}, {128, 128, 128, 128, 128, 128, 128, 128, 128, 128, 128}},
		},
		{
			{{202, 24, 213, 235, 186, 191, 220, 160, 240, 175, 255}, {126, 38, 182, 232, 169, 184, 228, 174, 255, 187, 128}, {61, 46, 138, 219, 151, 178, 240, 170, 255, 216, 128}},
			{{1, 112, 230, 250, 199, 191, 247, 159, 255, 255, 128}, {166, 109, 228, 252, 211, 215, 255, 174, 128, 128, 128}, {39, 77, 162, 232, 172, 180, 245, 178, 255, 255, 128}},
			{{1, 52, 220, 246, 198, 199, 249, 220, 255, 255, 128}, {124, 74, 191, 243, 183, 193, 250, 221, 255, 255, 128}, {24, 71, 130, 219, 154, 170, 243, 182, 255, 255, 128}},
			{{1, 182, 225, 249, 219, 240, 255, 224, 128, 128, 128}, {149, 150, 226, 252, 216, 205, 255, 171, 128, 128, 128}, {28, 108, 170, 242, 183, 194, 254, 223, 255, 255, 128}},
			{{1, 81, 230, 252, 204, 203, 255, 192, 128, 128, 128}, {123, 102, 209, 247, 188, 196, 255, 233, 128, 128, 128}, {20, 95, 153, 243, 164, 173, 255, 203, 128, 128, 128}},
			{{1, 222, 248, 255, 216, 213, 128, 128, 128, 128, 128}, {168, 175, 246, 252, 235, 205, 255, 255, 128, 128, 128}, {47, 116, 215, 255, 211, 212, 255, 255, 128, 128, 128}},
			{{1, 121, 236, 253, 212, 214, 255, 255, 128, 128, 128}, {141, 84, 213, 252, 201, 202, 255, 219, 128, 128, 128}, {42, 80, 160, 240, 162, 185, 255, 205, 128, 128, 128}},
			{{1, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {244, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}, {238, 1, 255, 128, 128, 128, 128, 128, 128, 128, 128}},
		},
	}
)

// webpContainer 保存解析后的RIFF WEBP块定位、扩展头画布宽高、EXIF方向与DPI、ANIM全局背景色与首帧ANMF帧头元数据
type webpContainer struct {
	width         int
	height        int
	orientation   int
	dpiX          float64
	dpiY          float64
	hasVP8X       bool
	hasANIM       bool
	bgColor       [4]uint8
	hasANMF       bool
	frameX        int
	frameY        int
	frameW        int
	frameH        int
	frameDuration int
	frameFlags    byte
	vp8           []byte
	vp8l          []byte
	alph          []byte
}

// vp8lBitReader 提供WebP无损位流的LSB-first高效位读取器
type vp8lBitReader struct {
	data   []byte
	pos    int
	bitBuf uint64
	bitCnt uint
	eof    bool
}

// vp8lHuffNode 表示VP8L Huffman解码二叉树节点
type vp8lHuffNode struct {
	left   int32
	right  int32
	symbol int32
}

// vp8lHuffTree 表示VP8L Canonical Huffman解码树
type vp8lHuffTree struct {
	single bool
	symbol int32
	nodes  []vp8lHuffNode
}

// vp8lHuffGroup 保存一组5棵VP8L像素通道与距离Huffman解码树
type vp8lHuffGroup struct {
	trees [5]vp8lHuffTree
}

// vp8lTransform 保存单个VP8L图像逆变换参数与子图数据
type vp8lTransform struct {
	kind     int
	width    int
	height   int
	sizeBits int
	pix      []uint32
}

// vp8BoolDecoder 实现RFC 6386标准VP8布尔算术解码器
type vp8BoolDecoder struct {
	data     []byte
	pos      int
	rng      uint32
	val      uint32
	bitCnt   int
	eofBytes int
}

// vp8Quant 保存单个VP8分段的6类系数反量化步长
type vp8Quant struct {
	y1DC int32
	y1AC int32
	y2DC int32
	y2AC int32
	uvDC int32
	uvAC int32
}

// isWebPData 识别RIFF WEBP容器头魔数
// 入参: data 待检测原始字节切片
// 返回: bool 是否为RIFF WEBP数据
func isWebPData(data []byte) bool {
	return len(data) >= 12 && string(data[0:4]) == "RIFF" && string(data[8:12]) == "WEBP"
}

// parseWebPBitstreamDims 从VP8L或VP8关键帧头解析实际编码帧宽高
// 入参: vp8l VP8L块载荷切片, vp8 VP8块载荷切片
// 返回: int 帧像素宽度, int 帧像素高度, bool 是否存在编码帧块, error 帧头损坏错误
func parseWebPBitstreamDims(vp8l, vp8 []byte) (int, int, bool, error) {
	if len(vp8l) > 0 {
		if len(vp8l) < 5 || vp8l[0] != 0x2F {
			return 0, 0, true, fmt.Errorf("invalid vp8l signature")
		}
		bits := binary.LittleEndian.Uint32(vp8l[1:5])
		return int(bits&0x3FFF) + 1, int((bits>>14)&0x3FFF) + 1, true, nil
	}
	if len(vp8) > 0 {
		if len(vp8) < 10 || vp8[0]&1 != 0 || vp8[3] != 0x9D || vp8[4] != 0x01 || vp8[5] != 0x2A {
			return 0, 0, true, fmt.Errorf("invalid vp8 keyframe header")
		}
		w := int(binary.LittleEndian.Uint16(vp8[6:8]) & 0x3FFF)
		h := int(binary.LittleEndian.Uint16(vp8[8:10]) & 0x3FFF)
		if w <= 0 || h <= 0 {
			return 0, 0, true, fmt.Errorf("invalid vp8 dimensions")
		}
		return w, h, true, nil
	}
	return 0, 0, false, nil
}

// parseWebPContainer 扫描RIFF WEBP容器块提取VP8X、ALPH、VP8与VP8L载荷
// 入参: data WebP原始字节切片
// 返回: *webpContainer 解析后的容器结构, error 容器头或尺寸错误
func parseWebPContainer(data []byte) (*webpContainer, error) {
	if !isWebPData(data) {
		return nil, fmt.Errorf("invalid webp header")
	}
	c := &webpContainer{orientation: 1}
	pos := 12
	for len(data)-pos >= 8 {
		tag := string(data[pos : pos+4])
		rawSize := binary.LittleEndian.Uint32(data[pos+4 : pos+8])
		pos += 8
		if uint64(rawSize) > uint64(len(data)-pos) {
			return nil, fmt.Errorf("truncated webp chunk %q", tag)
		}
		size := int(rawSize)
		payload := data[pos : pos+size]
		pos += size
		if size&1 != 0 && pos < len(data) {
			pos++
		}
		switch tag {
		case "VP8X":
			if len(payload) < 10 {
				return nil, fmt.Errorf("truncated webp vp8x chunk")
			}
			c.hasVP8X = true
			c.width = 1 + (int(payload[4]) | (int(payload[5]) << 8) | (int(payload[6]) << 16))
			c.height = 1 + (int(payload[7]) | (int(payload[8]) << 8) | (int(payload[9]) << 16))
		case "ANIM":
			if len(payload) < 6 {
				return nil, fmt.Errorf("truncated webp anim chunk")
			}
			if !c.hasANIM {
				c.hasANIM = true
				c.bgColor = [4]uint8{payload[2], payload[1], payload[0], payload[3]}
			}
		case "ALPH":
			if c.alph == nil {
				c.alph = payload
			}
		case "VP8 ":
			if c.vp8 == nil {
				c.vp8 = payload
			}
		case "VP8L":
			if c.vp8l == nil {
				c.vp8l = payload
			}
		case "EXIF":
			exifData := payload
			if len(exifData) >= 6 && string(exifData[:6]) == "Exif\x00\x00" {
				exifData = exifData[6:]
			}
			ex, ey, ori, hasOri := parseExifMetaDetailed(exifData)
			if (c.dpiX <= 0 || c.dpiY <= 0) && ex > 0 && ey > 0 {
				c.dpiX, c.dpiY = ex, ey
			}
			if hasOri && c.orientation == 1 {
				c.orientation = ori
			}
		case "ANMF":
			if len(payload) < 16 {
				return nil, fmt.Errorf("truncated webp anmf chunk")
			}
			if c.vp8 == nil && c.vp8l == nil {
				c.hasANMF = true
				c.frameX = (int(payload[0]) | (int(payload[1]) << 8) | (int(payload[2]) << 16)) * 2
				c.frameY = (int(payload[3]) | (int(payload[4]) << 8) | (int(payload[5]) << 16)) * 2
				c.frameW = 1 + (int(payload[6]) | (int(payload[7]) << 8) | (int(payload[8]) << 16))
				c.frameH = 1 + (int(payload[9]) | (int(payload[10]) << 8) | (int(payload[11]) << 16))
				c.frameDuration = int(payload[12]) | (int(payload[13]) << 8) | (int(payload[14]) << 16)
				c.frameFlags = payload[15]
				sub := payload[16:]
				for sp := 0; len(sub)-sp >= 8; {
					stag := string(sub[sp : sp+4])
					rawSubSize := binary.LittleEndian.Uint32(sub[sp+4 : sp+8])
					sp += 8
					if uint64(rawSubSize) > uint64(len(sub)-sp) {
						return nil, fmt.Errorf("truncated webp anmf subchunk %q", stag)
					}
					ssz := int(rawSubSize)
					spay := sub[sp : sp+ssz]
					sp += ssz
					if ssz&1 != 0 && sp < len(sub) {
						sp++
					}
					switch stag {
					case "ALPH":
						if c.alph == nil {
							c.alph = spay
						}
					case "VP8 ":
						if c.vp8 == nil {
							c.vp8 = spay
						}
					case "VP8L":
						if c.vp8l == nil {
							c.vp8l = spay
						}
					}
				}
			}
		}
	}
	fw, fh, hasFrame, err := parseWebPBitstreamDims(c.vp8l, c.vp8)
	if err != nil {
		return nil, err
	}
	if !hasFrame {
		return nil, fmt.Errorf("missing webp image frame")
	}
	if c.hasVP8X {
		if c.hasANMF {
			if fw > c.width || fh > c.height {
				return nil, fmt.Errorf("webp frame dimensions exceed canvas")
			}
		} else if fw != c.width || fh != c.height {
			return nil, fmt.Errorf("webp vp8x dimensions mismatch bitstream")
		}
	} else {
		c.width = fw
		c.height = fh
	}
	if c.width <= 0 || c.height <= 0 {
		return nil, fmt.Errorf("invalid webp dimensions")
	}
	return c, nil
}

// probeWebP 探测WebP图像的格式、EXIF方向校正后的显示宽高尺寸与DPI
// 入参: data WebP原始字节切片
// 返回: Info 探测后的图像格式、尺寸与分辨率信息, error 解析错误
func probeWebP(data []byte) (Info, error) {
	c, err := parseWebPContainer(data)
	if err != nil {
		return Info{}, err
	}
	w, h := c.width, c.height
	dpiX, dpiY := c.dpiX, c.dpiY
	if c.orientation >= 5 && c.orientation <= 8 {
		w, h = h, w
		dpiX, dpiY = dpiY, dpiX
	}
	return Info{Format: "webp", Width: w, Height: h, DPIX: dpiX, DPIY: dpiY}, nil
}

// decodeWebPWithLimits 按指定上下文与资源上限解码VP8L无损或VP8有损关键帧及动画首帧WebP为预乘*image.RGBA
// 入参: ctx 取消上下文, data WebP原始字节切片, lim 规范化后的资源上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, Info 图像元信息, error 解码、限额或取消错误
func decodeWebPWithLimits(ctx context.Context, data []byte, lim resolvedLimits) (*stdimg.RGBA, Info, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, Info{}, err
	}
	c, err := parseWebPContainer(data)
	if err != nil {
		return nil, Info{}, err
	}
	if err := checkDecodeDimensionsWithLimits(c.width, c.height, lim); err != nil {
		return nil, Info{}, err
	}
	var rgba *stdimg.RGBA
	if len(c.vp8l) > 0 {
		rgba, err = decodeVP8LWithLimits(ctx, c.vp8l, lim)
	} else if len(c.vp8) > 0 {
		rgba, err = decodeVP8KeyframeWithLimits(ctx, c.vp8, c.alph, lim)
	} else {
		return nil, Info{}, fmt.Errorf("missing webp bitstream chunk")
	}
	if err != nil {
		return nil, Info{}, err
	}
	if err := ctx.Err(); err != nil {
		return nil, Info{}, err
	}
	if c.hasANMF && c.hasVP8X {
		useBlend := c.frameFlags&0x02 == 0
		hasBG := c.hasANIM && c.bgColor[3] > 0
		frameFits := c.frameX == 0 && c.frameY == 0 && rgba.Bounds().Dx() == c.width && rgba.Bounds().Dy() == c.height
		if !frameFits || (hasBG && useBlend) {
			canvas := stdimg.NewRGBA(stdimg.Rect(0, 0, c.width, c.height))
			if hasBG {
				bgA := c.bgColor[3]
				bgR := premulByte(c.bgColor[0], bgA)
				bgG := premulByte(c.bgColor[1], bgA)
				bgB := premulByte(c.bgColor[2], bgA)
				for y := 0; y < c.height; y++ {
					if y&255 == 0 {
						if err := ctx.Err(); err != nil {
							return nil, Info{}, err
						}
					}
					row := canvas.Pix[y*canvas.Stride:]
					for x := 0; x < c.width; x++ {
						o := x * 4
						row[o], row[o+1], row[o+2], row[o+3] = bgR, bgG, bgB, bgA
					}
				}
			}
			srcW := rgba.Bounds().Dx()
			srcH := rgba.Bounds().Dy()
			if c.frameX >= 0 && c.frameY >= 0 && c.frameX < c.width && c.frameY < c.height {
				copyW := srcW
				if maxW := c.width - c.frameX; copyW > maxW {
					copyW = maxW
				}
				copyH := srcH
				if maxH := c.height - c.frameY; copyH > maxH {
					copyH = maxH
				}
				if copyW > 0 && copyH > 0 {
					if !useBlend || !hasBG {
						rowBytes := copyW * 4
						for y := 0; y < copyH; y++ {
							if y&255 == 0 {
								if err := ctx.Err(); err != nil {
									return nil, Info{}, err
								}
							}
							srcOff := y * rgba.Stride
							dstOff := (c.frameY+y)*canvas.Stride + c.frameX*4
							copy(canvas.Pix[dstOff:dstOff+rowBytes], rgba.Pix[srcOff:srcOff+rowBytes])
						}
					} else {
						for y := 0; y < copyH; y++ {
							if y&255 == 0 {
								if err := ctx.Err(); err != nil {
									return nil, Info{}, err
								}
							}
							srcRow := rgba.Pix[y*rgba.Stride:]
							dstRow := canvas.Pix[(c.frameY+y)*canvas.Stride+c.frameX*4:]
							for x := 0; x < copyW; x++ {
								o := x * 4
								sa := srcRow[o+3]
								if sa == 255 {
									dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = srcRow[o], srcRow[o+1], srcRow[o+2], 255
								} else if sa > 0 {
									invA := uint32(255 - sa)
									r := uint32(srcRow[o]) + (uint32(dstRow[o])*invA+127)/255
									g := uint32(srcRow[o+1]) + (uint32(dstRow[o+1])*invA+127)/255
									b := uint32(srcRow[o+2]) + (uint32(dstRow[o+2])*invA+127)/255
									a := uint32(sa) + (uint32(dstRow[o+3])*invA+127)/255
									if r > 255 {
										r = 255
									}
									if g > 255 {
										g = 255
									}
									if b > 255 {
										b = 255
									}
									if a > 255 {
										a = 255
									}
									dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = uint8(r), uint8(g), uint8(b), uint8(a)
								}
							}
						}
					}
				}
			}
			rgba = canvas
		}
	}
	dpiX, dpiY := c.dpiX, c.dpiY
	if c.orientation >= 2 && c.orientation <= 8 {
		var oerr error
		rgba, oerr = applyOrientationRGBAContext(ctx, rgba, c.orientation)
		if oerr != nil {
			return nil, Info{}, oerr
		}
		if c.orientation >= 5 {
			dpiX, dpiY = dpiY, dpiX
		}
	}
	info := Info{Format: "webp", Width: rgba.Bounds().Dx(), Height: rgba.Bounds().Dy(), DPIX: dpiX, DPIY: dpiY}
	return rgba, info, nil
}

// vp8lSubsampleSize 按VP8L块移位计算子图尺寸ceil(size / (1<<bits))
// 入参: size 原图维度像素数, bits 块尺寸对数位移
// 返回: int 子图维度像素数
func vp8lSubsampleSize(size, bits int) int {
	return (size + (1 << bits) - 1) >> bits
}

// decodeVP8LWithLimits 按指定上下文与资源上限解码完整VP8L无损位流为预乘*image.RGBA
// 入参: ctx 取消上下文, data VP8L块载荷字节切片, lim 规范化后的资源上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, error 签名、版本、限额、取消或解码错误
func decodeVP8LWithLimits(ctx context.Context, data []byte, lim resolvedLimits) (*stdimg.RGBA, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) < 5 || data[0] != 0x2F {
		return nil, fmt.Errorf("invalid vp8l signature")
	}
	hdr := binary.LittleEndian.Uint32(data[1:5])
	width := int(hdr&0x3FFF) + 1
	height := int((hdr>>14)&0x3FFF) + 1
	version := (hdr >> 29) & 7
	if version != 0 {
		return nil, fmt.Errorf("unsupported vp8l version %d", version)
	}
	if err := checkDecodeAmplificationWithLimits(width, height, len(data)-5, maxVP8LAmplifyPixelsPerByte, lim); err != nil {
		return nil, err
	}
	br := &vp8lBitReader{data: data[5:]}
	pix, err := decodeVP8LStreamWithLimits(ctx, br, width, height, true, lim)
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, width, height))
	for y := 0; y < height; y++ {
		if y&255 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		dstRow := dst.Pix[y*dst.Stride:]
		srcRow := pix[y*width : (y+1)*width]
		for x := 0; x < width; x++ {
			px := srcRow[x]
			a := uint8(px >> 24)
			r := premulByte(uint8(px>>16), a)
			g := premulByte(uint8(px>>8), a)
			b := premulByte(uint8(px), a)
			o := x * 4
			dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = r, g, b, a
		}
	}
	return dst, nil
}

// decodeVP8LStreamWithLimits 按指定上下文与资源上限解码VP8L顶层或子图像素流
// 入参: ctx 取消上下文, br VP8L位读取器, width 图像像素宽度, height 图像像素高度, topLevel 是否为顶层图像流, lim 规范化后的资源上限
// 返回: []uint32 解码后的ARGB像素数组, error 位流、限额、取消或变换解码错误
func decodeVP8LStreamWithLimits(ctx context.Context, br *vp8lBitReader, width, height int, topLevel bool, lim resolvedLimits) ([]uint32, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if err := checkDecodeDimensionsWithLimits(width, height, lim); err != nil {
		return nil, err
	}
	curW := width
	var transforms []vp8lTransform
	if topLevel {
		var seenTransform [4]bool
		for {
			hasTransform := br.readBits(1)
			if br.eof {
				return nil, fmt.Errorf("truncated vp8l transform header")
			}
			if hasTransform == 0 {
				break
			}
			kind := int(br.readBits(2))
			if br.eof {
				return nil, fmt.Errorf("truncated vp8l transform header")
			}
			if kind < 0 || kind >= len(seenTransform) || seenTransform[kind] {
				return nil, fmt.Errorf("duplicate or invalid vp8l transform %d", kind)
			}
			seenTransform[kind] = true
			switch kind {
			case vp8lTransformPredictor, vp8lTransformColor:
				sizeBits := int(br.readBits(3)) + 2
				if br.eof {
					return nil, fmt.Errorf("truncated vp8l transform header")
				}
				tw := vp8lSubsampleSize(curW, sizeBits)
				th := vp8lSubsampleSize(height, sizeBits)
				tpix, err := decodeVP8LStreamWithLimits(ctx, br, tw, th, false, lim)
				if err != nil {
					return nil, err
				}
				transforms = append(transforms, vp8lTransform{
					kind:     kind,
					width:    curW,
					height:   height,
					sizeBits: sizeBits,
					pix:      tpix,
				})
			case vp8lTransformSubGreen:
				transforms = append(transforms, vp8lTransform{
					kind:   kind,
					width:  curW,
					height: height,
				})
			case vp8lTransformPalette:
				palSize := int(br.readBits(8)) + 1
				if br.eof {
					return nil, fmt.Errorf("truncated vp8l palette header")
				}
				palPix, err := decodeVP8LStreamWithLimits(ctx, br, palSize, 1, false, lim)
				if err != nil {
					return nil, err
				}
				for i := 1; i < len(palPix); i++ {
					palPix[i] = vp8lAddPixels(palPix[i], palPix[i-1])
				}
				widthBits := 0
				if palSize <= 2 {
					widthBits = 3
				} else if palSize <= 4 {
					widthBits = 2
				} else if palSize <= 16 {
					widthBits = 1
				}
				transforms = append(transforms, vp8lTransform{
					kind:     kind,
					width:    curW,
					height:   height,
					sizeBits: widthBits,
					pix:      palPix,
				})
				curW = vp8lSubsampleSize(curW, widthBits)
			}
		}
	}
	colorCacheBits := 0
	hasCache := br.readBits(1)
	if br.eof {
		return nil, fmt.Errorf("truncated vp8l color cache header")
	}
	if hasCache == 1 {
		colorCacheBits = int(br.readBits(4))
		if br.eof {
			return nil, fmt.Errorf("truncated vp8l color cache header")
		}
		if colorCacheBits < 1 || colorCacheBits > 11 {
			return nil, fmt.Errorf("invalid vp8l color cache bits %d", colorCacheBits)
		}
	}
	var huffMeta []uint32
	huffBits := 0
	numGroups := 1
	if topLevel {
		hasMeta := br.readBits(1)
		if br.eof {
			return nil, fmt.Errorf("truncated vp8l meta huffman header")
		}
		if hasMeta == 1 {
			huffBits = int(br.readBits(3)) + 2
			if br.eof {
				return nil, fmt.Errorf("truncated vp8l meta huffman header")
			}
			mw := vp8lSubsampleSize(curW, huffBits)
			mh := vp8lSubsampleSize(height, huffBits)
			var err error
			huffMeta, err = decodeVP8LStreamWithLimits(ctx, br, mw, mh, false, lim)
			if err != nil {
				return nil, err
			}
			maxGroup := 0
			for _, v := range huffMeta {
				g := int((v >> 8) & 0xFFFF)
				if g > maxGroup {
					maxGroup = g
				}
			}
			numGroups = maxGroup + 1
		}
	}
	if uint64(numGroups)*20 > br.remBits() {
		return nil, fmt.Errorf("truncated vp8l huffman groups")
	}
	cacheSize := 0
	if colorCacheBits > 0 {
		cacheSize = 1 << colorCacheBits
	}
	alphabetSizes := [5]int{
		vp8lNumLiteralCodes + vp8lNumLengthCodes + cacheSize,
		vp8lNumLiteralCodes,
		vp8lNumLiteralCodes,
		vp8lNumLiteralCodes,
		vp8lNumDistanceCodes,
	}
	groups := make([]vp8lHuffGroup, numGroups)
	for g := 0; g < numGroups; g++ {
		for t := 0; t < 5; t++ {
			tree, err := readVP8LHuffTree(br, alphabetSizes[t])
			if err != nil {
				return nil, err
			}
			groups[g].trees[t] = tree
		}
	}
	totalPixels64, ok := mulUint64(uint64(curW), uint64(height))
	if !ok || totalPixels64 > uint64(math.MaxInt) || (lim.checkPixels && totalPixels64 > lim.maxPixels) || (lim.checkMemory && totalPixels64 > lim.maxMemory/4) {
		return nil, fmt.Errorf("%w: vp8l pixel buffer exceeds limit", ErrLimitExceeded)
	}
	if topLevel {
		if err := checkDecodeAmplificationWithLimits(curW, height, len(br.data), maxVP8LPackedPixelsPerByte, lim); err != nil {
			return nil, err
		}
	}
	totalPixels := int(totalPixels64)
	pix := make([]uint32, totalPixels)
	var colorCache []uint32
	if cacheSize > 0 {
		colorCache = make([]uint32, cacheSize)
	}
	metaW := 0
	if len(huffMeta) > 0 {
		metaW = vp8lSubsampleSize(curW, huffBits)
	}
	groupIdx := 0
	for pos := 0; pos < totalPixels; {
		if pos&65535 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if len(huffMeta) > 0 {
			x := pos % curW
			y := pos / curW
			groupIdx = int((huffMeta[(y>>huffBits)*metaW+(x>>huffBits)] >> 8) & 0xFFFF)
			if groupIdx >= len(groups) {
				groupIdx = 0
			}
		}
		grp := &groups[groupIdx]
		sym, err := grp.trees[0].decode(br)
		if err != nil {
			return nil, err
		}
		if sym < vp8lNumLiteralCodes {
			r, err := grp.trees[1].decode(br)
			if err != nil {
				return nil, err
			}
			b, err := grp.trees[2].decode(br)
			if err != nil {
				return nil, err
			}
			a, err := grp.trees[3].decode(br)
			if err != nil {
				return nil, err
			}
			argb := (uint32(a&0xFF) << 24) | (uint32(r&0xFF) << 16) | (uint32(sym&0xFF) << 8) | uint32(b&0xFF)
			pix[pos] = argb
			if colorCacheBits > 0 {
				colorCache[(0x1e35a7bd*argb)>>uint(32-colorCacheBits)] = argb
			}
			pos++
		} else if sym < vp8lNumLiteralCodes+vp8lNumLengthCodes {
			length := vp8lReadPrefixCode(br, int(sym)-vp8lNumLiteralCodes)
			if br.eof {
				return nil, fmt.Errorf("truncated vp8l lz77 length")
			}
			distSym, err := grp.trees[4].decode(br)
			if err != nil {
				return nil, err
			}
			distCode := vp8lReadPrefixCode(br, int(distSym))
			if br.eof {
				return nil, fmt.Errorf("truncated vp8l lz77 distance")
			}
			dist := vp8lPlaneDistance(curW, distCode)
			if dist > pos || length <= 0 {
				return nil, fmt.Errorf("invalid vp8l lz77 back-reference")
			}
			if length > totalPixels-pos {
				length = totalPixels - pos
			}
			for i := 0; i < length; i++ {
				argb := pix[pos-dist]
				pix[pos] = argb
				if colorCacheBits > 0 {
					colorCache[(0x1e35a7bd*argb)>>uint(32-colorCacheBits)] = argb
				}
				pos++
			}
		} else {
			cIdx := int(sym) - (vp8lNumLiteralCodes + vp8lNumLengthCodes)
			if cIdx < 0 || cIdx >= len(colorCache) {
				return nil, fmt.Errorf("invalid vp8l color cache index")
			}
			argb := colorCache[cIdx]
			pix[pos] = argb
			colorCache[(0x1e35a7bd*argb)>>uint(32-colorCacheBits)] = argb
			pos++
		}
	}
	for i := len(transforms) - 1; i >= 0; i-- {
		pix = applyVP8LInverseTransform(pix, transforms[i])
	}
	return pix, nil
}

// vp8lReadPrefixCode 解码VP8L LZ77长度或距离前缀码
// 入参: br VP8L位读取器, sym 前缀符号索引
// 返回: int 解码后的实际长度或距离码值
func vp8lReadPrefixCode(br *vp8lBitReader, sym int) int {
	if sym < 4 {
		return sym + 1
	}
	extraBits := (sym - 2) >> 1
	offset := (2 + (sym & 1)) << uint(extraBits)
	return offset + int(br.readBits(uint(extraBits))) + 1
}

// vp8lPlaneDistance 将VP8L 2D平面距离码映射为像素一维回退距离
// 入参: width 当前行像素宽度, distCode 2D平面距离码
// 返回: int 一维像素回退距离
func vp8lPlaneDistance(width, distCode int) int {
	if distCode > 120 {
		return distCode - 120
	}
	if distCode <= 0 {
		return 1
	}
	xy := vp8lDistMap[distCode-1]
	dist := int(xy[1])*width + int(xy[0])
	if dist < 1 {
		return 1
	}
	return dist
}

// readVP8LHuffTree 从位流读取单棵VP8L Simple或Normal Canonical Huffman解码树
// 入参: br VP8L位读取器, alphabetSize 符号表大小
// 返回: vp8lHuffTree 构建后的Huffman解码树, error 码表读取或构树错误
func readVP8LHuffTree(br *vp8lBitReader, alphabetSize int) (vp8lHuffTree, error) {
	isSimple := br.readBits(1)
	if br.eof {
		return vp8lHuffTree{}, fmt.Errorf("truncated vp8l huffman tree")
	}
	if isSimple == 1 {
		numSyms := int(br.readBits(1)) + 1
		isFirst8 := br.readBits(1)
		sym0 := int32(br.readBits(1 + 7*uint(isFirst8)))
		if br.eof {
			return vp8lHuffTree{}, fmt.Errorf("truncated vp8l simple huffman tree")
		}
		if int(sym0) >= alphabetSize {
			return vp8lHuffTree{}, fmt.Errorf("vp8l simple huffman symbol out of range")
		}
		if numSyms == 1 {
			return vp8lHuffTree{single: true, symbol: sym0}, nil
		}
		sym1 := int32(br.readBits(8))
		if br.eof {
			return vp8lHuffTree{}, fmt.Errorf("truncated vp8l simple huffman tree")
		}
		if int(sym1) >= alphabetSize {
			return vp8lHuffTree{}, fmt.Errorf("vp8l simple huffman symbol out of range")
		}
		nodes := []vp8lHuffNode{
			{left: 1, right: 2, symbol: -1},
			{left: -1, right: -1, symbol: sym0},
			{left: -1, right: -1, symbol: sym1},
		}
		return vp8lHuffTree{nodes: nodes}, nil
	}
	numCodeLengths := int(br.readBits(4)) + 4
	if br.eof {
		return vp8lHuffTree{}, fmt.Errorf("truncated vp8l code length header")
	}
	if numCodeLengths > len(vp8lCodeLengthOrder) {
		return vp8lHuffTree{}, fmt.Errorf("invalid vp8l code length count")
	}
	clLengths := make([]int, len(vp8lCodeLengthOrder))
	for i := 0; i < numCodeLengths; i++ {
		clLengths[vp8lCodeLengthOrder[i]] = int(br.readBits(3))
	}
	if br.eof {
		return vp8lHuffTree{}, fmt.Errorf("truncated vp8l code length table")
	}
	clTree, err := buildVP8LHuffTree(clLengths)
	if err != nil {
		return vp8lHuffTree{}, err
	}
	maxSymbol := alphabetSize
	hasMaxSym := br.readBits(1)
	if br.eof {
		return vp8lHuffTree{}, fmt.Errorf("truncated vp8l max symbol")
	}
	if hasMaxSym == 1 {
		lenNBits := 2 + 2*uint(br.readBits(3))
		maxSymbol = 2 + int(br.readBits(lenNBits))
		if br.eof {
			return vp8lHuffTree{}, fmt.Errorf("truncated vp8l max symbol")
		}
		if maxSymbol > alphabetSize {
			return vp8lHuffTree{}, fmt.Errorf("invalid vp8l max symbol")
		}
	}
	codeLengths := make([]int, alphabetSize)
	prevLen := 8
	for sym := 0; sym < alphabetSize; {
		if maxSymbol == 0 {
			break
		}
		maxSymbol--
		cl, derr := clTree.decode(br)
		if derr != nil {
			return vp8lHuffTree{}, derr
		}
		if cl < 16 {
			codeLengths[sym] = int(cl)
			sym++
			if cl != 0 {
				prevLen = int(cl)
			}
		} else {
			var repeat int
			val := 0
			switch cl {
			case 16:
				repeat = int(br.readBits(2)) + 3
				val = prevLen
			case 17:
				repeat = int(br.readBits(3)) + 3
			case 18:
				repeat = int(br.readBits(7)) + 11
			default:
				return vp8lHuffTree{}, fmt.Errorf("invalid vp8l code length symbol %d", cl)
			}
			if br.eof {
				return vp8lHuffTree{}, fmt.Errorf("truncated vp8l code length repeat")
			}
			if sym+repeat > alphabetSize {
				return vp8lHuffTree{}, fmt.Errorf("vp8l code length repeat overflow")
			}
			for r := 0; r < repeat; r++ {
				codeLengths[sym] = val
				sym++
			}
		}
	}
	return buildVP8LHuffTree(codeLengths)
}

// buildVP8LHuffTree 由Canonical码长数组构建VP8L Huffman解码二叉树
// 入参: codeLengths 各符号对应的Huffman码长数组
// 返回: vp8lHuffTree 构建后的Huffman解码树, error 码长非法或码表溢出错误
func buildVP8LHuffTree(codeLengths []int) (vp8lHuffTree, error) {
	var blCount [16]int
	nonZero := 0
	singleSym := int32(0)
	for sym, l := range codeLengths {
		if l < 0 || l > 15 {
			return vp8lHuffTree{}, fmt.Errorf("invalid huffman code length %d", l)
		}
		if l > 0 {
			blCount[l]++
			nonZero++
			singleSym = int32(sym)
		}
	}
	if nonZero == 0 {
		return vp8lHuffTree{}, fmt.Errorf("empty vp8l huffman code lengths")
	}
	if nonZero == 1 {
		return vp8lHuffTree{single: true, symbol: singleSym}, nil
	}
	left := 1
	for b := 1; b <= 15; b++ {
		left <<= 1
		left -= blCount[b]
		if left < 0 {
			return vp8lHuffTree{}, fmt.Errorf("oversubscribed vp8l huffman tree")
		}
	}
	var nextCode [16]int
	code := 0
	for bits := 1; bits <= 15; bits++ {
		code = (code + blCount[bits-1]) << 1
		nextCode[bits] = code
	}
	nodes := make([]vp8lHuffNode, 1, nonZero*2)
	nodes[0] = vp8lHuffNode{left: -1, right: -1, symbol: -1}
	for sym, l := range codeLengths {
		if l == 0 {
			continue
		}
		c := nextCode[l]
		nextCode[l]++
		cur := int32(0)
		for b := l - 1; b >= 0; b-- {
			bit := (c >> uint(b)) & 1
			if bit == 0 {
				if nodes[cur].left < 0 {
					nodes[cur].left = int32(len(nodes))
					nodes = append(nodes, vp8lHuffNode{left: -1, right: -1, symbol: -1})
				}
				cur = nodes[cur].left
			} else {
				if nodes[cur].right < 0 {
					nodes[cur].right = int32(len(nodes))
					nodes = append(nodes, vp8lHuffNode{left: -1, right: -1, symbol: -1})
				}
				cur = nodes[cur].right
			}
		}
		nodes[cur].symbol = int32(sym)
	}
	return vp8lHuffTree{nodes: nodes}, nil
}

// vp8lAddPixels 按通道模256累加两个ARGB像素
// 入参: a 首个ARGB像素, b 增量ARGB像素
// 返回: uint32 逐通道模256相加后的ARGB像素
func vp8lAddPixels(a, b uint32) uint32 {
	aa := ((a >> 24) + (b >> 24)) & 0xFF
	rr := ((a >> 16) + (b >> 16)) & 0xFF
	gg := ((a >> 8) + (b >> 8)) & 0xFF
	bb := (a + b) & 0xFF
	return (aa << 24) | (rr << 16) | (gg << 8) | bb
}

// vp8lAvg2 计算两个ARGB像素各通道的向下取整平均值
// 入参: a 首个ARGB像素, b 第二个ARGB像素
// 返回: uint32 逐通道向下取整均值ARGB像素
func vp8lAvg2(a, b uint32) uint32 {
	return (((a ^ b) & 0xFEFEFEFE) >> 1) + (a & b)
}

// vp8lClampByte 将有符号整数夹紧到[0,255]字节区间
// 入参: v 待夹紧整数值
// 返回: uint32 夹紧后的0-255无符号值
func vp8lClampByte(v int) uint32 {
	if v < 0 {
		return 0
	}
	if v > 255 {
		return 255
	}
	return uint32(v)
}

// vp8lSelect 实现VP8L Predictor模式11的梯度选择预测器
// 入参: l 左侧像素, t 上方像素, tl 左上方像素
// 返回: uint32 选中的预测ARGB像素
func vp8lSelect(l, t, tl uint32) uint32 {
	pl, pt := 0, 0
	for shift := uint(0); shift < 32; shift += 8 {
		lv := int((l >> shift) & 0xFF)
		tv := int((t >> shift) & 0xFF)
		tlv := int((tl >> shift) & 0xFF)
		p := lv + tv - tlv
		dl := p - lv
		if dl < 0 {
			dl = -dl
		}
		dt := p - tv
		if dt < 0 {
			dt = -dt
		}
		pl += dl
		pt += dt
	}
	if pl < pt {
		return l
	}
	return t
}

// vp8lClampAddSubFull 实现VP8L Predictor模式12的夹紧加减预测器
// 入参: a 左侧像素, b 上方像素, c 左上方像素
// 返回: uint32 夹紧预测后的ARGB像素
func vp8lClampAddSubFull(a, b, c uint32) uint32 {
	var out uint32
	for shift := uint(0); shift < 32; shift += 8 {
		av := int((a >> shift) & 0xFF)
		bv := int((b >> shift) & 0xFF)
		cv := int((c >> shift) & 0xFF)
		out |= vp8lClampByte(av+bv-cv) << shift
	}
	return out
}

// vp8lClampAddSubHalf 实现VP8L Predictor模式13的半步夹紧预测器
// 入参: a 基准预测像素, b 参考像素
// 返回: uint32 半步外推夹紧后的ARGB像素
func vp8lClampAddSubHalf(a, b uint32) uint32 {
	var out uint32
	for shift := uint(0); shift < 32; shift += 8 {
		av := int((a >> shift) & 0xFF)
		bv := int((b >> shift) & 0xFF)
		out |= vp8lClampByte(av+(av-bv)/2) << shift
	}
	return out
}

// vp8lColorTransformDelta 计算VP8L颜色变换有符号定点数增量
// 入参: t 颜色变换乘法系数, c 源颜色通道有符号值
// 返回: int8 右移5位后的通道增量
func vp8lColorTransformDelta(t, c int8) int8 {
	return int8((int32(t) * int32(c)) >> 5)
}

// applyVP8LInverseTransform 对像素缓冲执行单个VP8L逆变换
// 入参: pix 待逆变换ARGB像素数组, tr 变换参数与子图数据
// 返回: []uint32 逆变换后的ARGB像素数组
func applyVP8LInverseTransform(pix []uint32, tr vp8lTransform) []uint32 {
	switch tr.kind {
	case vp8lTransformSubGreen:
		for i, px := range pix {
			g := (px >> 8) & 0xFF
			r := ((px >> 16) + g) & 0xFF
			b := (px + g) & 0xFF
			pix[i] = (px & 0xFF00FF00) | (r << 16) | b
		}
		return pix
	case vp8lTransformColor:
		tw := vp8lSubsampleSize(tr.width, tr.sizeBits)
		for y := 0; y < tr.height; y++ {
			tRow := tr.pix[(y>>tr.sizeBits)*tw:]
			row := pix[y*tr.width:]
			for x := 0; x < tr.width; x++ {
				ct := tRow[x>>tr.sizeBits]
				g2r := int8(ct & 0xFF)
				g2b := int8((ct >> 8) & 0xFF)
				r2b := int8((ct >> 16) & 0xFF)
				px := row[x]
				a := px & 0xFF000000
				r := uint8(px >> 16)
				g := uint8(px >> 8)
				b := uint8(px)
				r = uint8(int(r) + int(vp8lColorTransformDelta(g2r, int8(g))))
				b = uint8(int(b) + int(vp8lColorTransformDelta(g2b, int8(g))) + int(vp8lColorTransformDelta(r2b, int8(r))))
				row[x] = a | (uint32(r) << 16) | (uint32(g) << 8) | uint32(b)
			}
		}
		return pix
	case vp8lTransformPredictor:
		w, h := tr.width, tr.height
		tw := vp8lSubsampleSize(w, tr.sizeBits)
		if len(pix) == 0 {
			return pix
		}
		pix[0] = vp8lAddPixels(pix[0], 0xFF000000)
		for x := 1; x < w; x++ {
			pix[x] = vp8lAddPixels(pix[x], pix[x-1])
		}
		for y := 1; y < h; y++ {
			rowStart := y * w
			pix[rowStart] = vp8lAddPixels(pix[rowStart], pix[rowStart-w])
			tRow := tr.pix[(y>>tr.sizeBits)*tw:]
			for x := 1; x < w; x++ {
				pos := rowStart + x
				mode := (tRow[x>>tr.sizeBits] >> 8) & 0x0F
				l := pix[pos-1]
				t := pix[pos-w]
				tl := pix[pos-w-1]
				trPx := pix[pos-w+1]
				var pred uint32
				switch mode {
				case 0:
					pred = 0xFF000000
				case 1:
					pred = l
				case 2:
					pred = t
				case 3:
					pred = trPx
				case 4:
					pred = tl
				case 5:
					pred = vp8lAvg2(vp8lAvg2(l, trPx), t)
				case 6:
					pred = vp8lAvg2(l, tl)
				case 7:
					pred = vp8lAvg2(l, t)
				case 8:
					pred = vp8lAvg2(tl, t)
				case 9:
					pred = vp8lAvg2(t, trPx)
				case 10:
					pred = vp8lAvg2(vp8lAvg2(l, tl), vp8lAvg2(t, trPx))
				case 11:
					pred = vp8lSelect(l, t, tl)
				case 12:
					pred = vp8lClampAddSubFull(l, t, tl)
				case 13:
					pred = vp8lClampAddSubHalf(vp8lAvg2(l, t), tl)
				default:
					pred = 0xFF000000
				}
				pix[pos] = vp8lAddPixels(pix[pos], pred)
			}
		}
		return pix
	case vp8lTransformPalette:
		out := make([]uint32, tr.width*tr.height)
		pal := tr.pix
		if tr.sizeBits == 0 {
			for i := 0; i < len(out) && i < len(pix); i++ {
				idx := int((pix[i] >> 8) & 0xFF)
				if idx < len(pal) {
					out[i] = pal[idx]
				}
			}
			return out
		}
		packedW := vp8lSubsampleSize(tr.width, tr.sizeBits)
		bitsPerPx := uint(8 >> uint(tr.sizeBits))
		mask := uint32((1 << bitsPerPx) - 1)
		perPack := 1 << uint(tr.sizeBits)
		for y := 0; y < tr.height; y++ {
			srcRow := pix[y*packedW:]
			dstRow := out[y*tr.width:]
			for x := 0; x < tr.width; x++ {
				packVal := (srcRow[x>>uint(tr.sizeBits)] >> 8) & 0xFF
				shift := uint(x&(perPack-1)) * bitsPerPx
				idx := int((packVal >> shift) & mask)
				if idx < len(pal) {
					dstRow[x] = pal[idx]
				}
			}
		}
		return out
	}
	return pix
}

// decodeWebPAlpha 解码WebP ALPH块的Alpha平面（支持未压缩与VP8L压缩及4种行滤波）
// 入参: alph ALPH块载荷字节切片, width 图像像素宽度, height 图像像素高度
// 返回: []uint8 还原后的Alpha通道字节平面, error 压缩或截断错误
func decodeWebPAlpha(alph []byte, width, height int) ([]uint8, error) {
	return decodeWebPAlphaWithLimits(context.Background(), alph, width, height, resolveDecodeLimits(0, 0))
}

// decodeWebPAlphaWithLimits 按指定上下文与资源上限解码WebP ALPH块的Alpha平面
// 入参: ctx 取消上下文, alph ALPH块载荷字节切片, width 图像像素宽度, height 图像像素高度, lim 规范化后的资源上限
// 返回: []uint8 还原后的Alpha通道字节平面, error 压缩、限额、取消或截断错误
func decodeWebPAlphaWithLimits(ctx context.Context, alph []byte, width, height int, lim resolvedLimits) ([]uint8, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(alph) < 1 {
		return nil, fmt.Errorf("empty webp alpha chunk")
	}
	if err := checkDecodeDimensionsWithLimits(width, height, lim); err != nil {
		return nil, err
	}
	comp := alph[0] & 0x03
	filter := (alph[0] >> 2) & 0x03
	total := width * height
	var plane []uint8
	switch comp {
	case 0:
		if len(alph)-1 < total {
			return nil, fmt.Errorf("truncated raw webp alpha")
		}
		plane = make([]uint8, total)
		copy(plane, alph[1:1+total])
	case 1:
		if err := checkDecodeAmplificationWithLimits(width, height, len(alph)-1, maxVP8LAmplifyPixelsPerByte, lim); err != nil {
			return nil, err
		}
		br := &vp8lBitReader{data: alph[1:]}
		pix, err := decodeVP8LStreamWithLimits(ctx, br, width, height, true, lim)
		if err != nil {
			return nil, err
		}
		plane = make([]uint8, total)
		for i, px := range pix {
			plane[i] = uint8((px >> 8) & 0xFF)
		}
	default:
		return nil, fmt.Errorf("unsupported webp alpha compression %d", comp)
	}
	switch filter {
	case 1:
		for x := 1; x < width; x++ {
			plane[x] += plane[x-1]
		}
		for y := 1; y < height; y++ {
			row := plane[y*width:]
			row[0] += plane[(y-1)*width]
			for x := 1; x < width; x++ {
				row[x] += row[x-1]
			}
		}
	case 2:
		for x := 1; x < width; x++ {
			plane[x] += plane[x-1]
		}
		for y := 1; y < height; y++ {
			row := plane[y*width:]
			prev := plane[(y-1)*width:]
			for x := 0; x < width; x++ {
				row[x] += prev[x]
			}
		}
	case 3:
		for x := 1; x < width; x++ {
			plane[x] += plane[x-1]
		}
		for y := 1; y < height; y++ {
			row := plane[y*width:]
			prev := plane[(y-1)*width:]
			row[0] += prev[0]
			for x := 1; x < width; x++ {
				p := int(row[x-1]) + int(prev[x]) - int(prev[x-1])
				if p < 0 {
					p = 0
				} else if p > 255 {
					p = 255
				}
				row[x] += uint8(p)
			}
		}
	}
	return plane, nil
}

// newVP8BoolDecoder 初始化RFC 6386 VP8布尔算术解码器
// 入参: data VP8分区原始字节切片
// 返回: *vp8BoolDecoder 初始化后的布尔算术解码器
func newVP8BoolDecoder(data []byte) *vp8BoolDecoder {
	d := &vp8BoolDecoder{data: data, rng: 255}
	if len(data) >= 2 {
		d.val = (uint32(data[0]) << 8) | uint32(data[1])
		d.pos = 2
	} else if len(data) == 1 {
		d.val = uint32(data[0]) << 8
		d.pos = 1
	}
	return d
}

// vp8Clamp127 将量化器索引夹紧到[0,127]
// 入参: v 待夹紧量化器索引
// 返回: int32 夹紧后的[0,127]索引值
func vp8Clamp127(v int32) int32 {
	if v < 0 {
		return 0
	}
	if v > 127 {
		return 127
	}
	return v
}

// vp8ClampByte 将重建像素值夹紧到[0,255]
// 入参: v 待夹紧有符号像素值
// 返回: uint8 夹紧后的8位像素值
func vp8ClampByte(v int32) uint8 {
	if v < 0 {
		return 0
	}
	if v > 255 {
		return 255
	}
	return uint8(v)
}

// vp8IWHT4x4 执行RFC 6386 4x4逆Walsh-Hadamard变换用于Y2块DC还原
// 入参: in 4x4反量化Y2系数输入数组指针, out 4x4还原后DC输出数组指针
func vp8IWHT4x4(in *[16]int32, out *[16]int32) {
	var tmp [16]int32
	for i := 0; i < 4; i++ {
		a1 := in[i] + in[12+i]
		b1 := in[4+i] + in[8+i]
		c1 := in[4+i] - in[8+i]
		d1 := in[i] - in[12+i]
		tmp[i] = a1 + b1
		tmp[4+i] = c1 + d1
		tmp[8+i] = a1 - b1
		tmp[12+i] = d1 - c1
	}
	for i := 0; i < 4; i++ {
		r := i * 4
		a1 := tmp[r] + tmp[r+3]
		b1 := tmp[r+1] + tmp[r+2]
		c1 := tmp[r+1] - tmp[r+2]
		d1 := tmp[r] - tmp[r+3]
		a2 := a1 + b1
		b2 := c1 + d1
		c2 := a1 - b1
		d2 := d1 - c1
		out[r] = (a2 + 3) >> 3
		out[r+1] = (b2 + 3) >> 3
		out[r+2] = (c2 + 3) >> 3
		out[r+3] = (d2 + 3) >> 3
	}
}

// vp8ClampByte64 将int64像素分量值饱和钳制到0..255
// 入参: v 原始有符号像素分量值
// 返回: uint8 钳制后的8位无符号像素分量
func vp8ClampByte64(v int64) uint8 {
	if v < 0 {
		return 0
	}
	if v > 255 {
		return 255
	}
	return uint8(v)
}

// vp8IDCT4x4 执行RFC 6386精确整数4x4逆DCT并将残差叠加至目标平面
// 入参: in 4x4反量化系数输入数组指针, dst 目标像素平面起始切片, stride 像素平面行步长
func vp8IDCT4x4(in *[16]int32, dst []uint8, stride int) {
	var tmp [16]int64
	for i := 0; i < 4; i++ {
		ip0, ip1, ip2, ip3 := int64(in[i]), int64(in[4+i]), int64(in[8+i]), int64(in[12+i])
		a1 := ip0 + ip2
		b1 := ip0 - ip2
		t1 := (ip1 * vp8SinPi8Sqrt2) >> 16
		t2 := ip3 + ((ip3 * vp8CosPi8Sqrt2Minus1) >> 16)
		c1 := t1 - t2
		t1 = ip1 + ((ip1 * vp8CosPi8Sqrt2Minus1) >> 16)
		t2 = (ip3 * vp8SinPi8Sqrt2) >> 16
		d1 := t1 + t2
		tmp[i] = a1 + d1
		tmp[12+i] = a1 - d1
		tmp[4+i] = b1 + c1
		tmp[8+i] = b1 - c1
	}
	for i := 0; i < 4; i++ {
		r := i * 4
		ip0, ip1, ip2, ip3 := tmp[r], tmp[r+1], tmp[r+2], tmp[r+3]
		a1 := ip0 + ip2
		b1 := ip0 - ip2
		t1 := (ip1 * vp8SinPi8Sqrt2) >> 16
		t2 := ip3 + ((ip3 * vp8CosPi8Sqrt2Minus1) >> 16)
		c1 := t1 - t2
		t1 = ip1 + ((ip1 * vp8CosPi8Sqrt2Minus1) >> 16)
		t2 = (ip3 * vp8SinPi8Sqrt2) >> 16
		d1 := t1 + t2
		row := dst[i*stride:]
		row[0] = vp8ClampByte64(int64(row[0]) + ((a1 + d1 + 4) >> 3))
		row[1] = vp8ClampByte64(int64(row[1]) + ((b1 + c1 + 4) >> 3))
		row[2] = vp8ClampByte64(int64(row[2]) + ((b1 - c1 + 4) >> 3))
		row[3] = vp8ClampByte64(int64(row[3]) + ((a1 - d1 + 4) >> 3))
	}
}

// vp8DecodeCoeffBlock 从Token分区解码单个4x4残差系数块并返回是否有非零系数
// 入参: bd Token分区布尔解码器, probs 系数概率表指针, planeType 平面类型编号(0-3), startIdx 起始扫描索引(0或1), ctx 邻块非零状态计数(0-2), dqDC 直流反量化步长, dqAC 交流反量化步长, out 输出4x4反量化系数数组指针
// 返回: int 是否存在非零系数（1有，0无）
func vp8DecodeCoeffBlock(bd *vp8BoolDecoder, probs *[4][8][3][11]uint8, planeType, startIdx, ctx int, dqDC, dqAC int32, out *[16]int32) int {
	for i := startIdx; i < 16; i++ {
		out[i] = 0
	}
	hasNZ := 0
	skipEOB := false
	for i := startIdx; i < 16; i++ {
		p := &probs[planeType][vp8Bands[i]][ctx]
		node := int8(0)
		if skipEOB {
			node = 2
		}
		for {
			if bd.readBool(p[node>>1]) != 0 {
				node = vp8CoeffTree[node+1]
			} else {
				node = vp8CoeffTree[node]
			}
			if node <= 0 {
				break
			}
		}
		tok := int(-node)
		if tok == 0 {
			break
		}
		if tok == 1 {
			ctx = 0
			skipEOB = true
			continue
		}
		skipEOB = false
		var v int32
		if tok <= 5 {
			v = int32(tok - 1)
		} else {
			cat := tok - 6
			v = vp8CatBase[cat]
			cp := vp8CatProbs[cat]
			var extra int32
			for _, pr := range cp {
				extra = (extra << 1) | int32(bd.readBool(pr))
			}
			v += extra
		}
		if bd.readBool(128) != 0 {
			v = -v
		}
		if i == 0 {
			out[vp8Zigzag[i]] = v * dqDC
		} else {
			out[vp8Zigzag[i]] = v * dqAC
		}
		hasNZ = 1
		if v == 1 || v == -1 {
			ctx = 1
		} else {
			ctx = 2
		}
	}
	return hasNZ
}

// vp8PredictSquare 执行16x16亮度或8x8色度帧内预测（DC/V/H/TM）
// 入参: plane 目标像素平面, stride 像素平面行步长, x 块左上角X坐标, y 块左上角Y坐标, size 预测块边长（16或8）, mode 帧内预测模式编号
func vp8PredictSquare(plane []uint8, stride, x, y, size, mode int) {
	hasTop := y > 0
	hasLeft := x > 0
	dst := plane[y*stride+x:]
	switch mode {
	case vp8DCPred:
		sum := 0
		shift := uint(0)
		if size == 16 {
			shift = 4
		} else {
			shift = 3
		}
		var dc uint8
		if hasTop && hasLeft {
			for i := 0; i < size; i++ {
				sum += int(plane[(y-1)*stride+x+i]) + int(plane[(y+i)*stride+x-1])
			}
			dc = uint8((sum + size) >> (shift + 1))
		} else if hasTop {
			for i := 0; i < size; i++ {
				sum += int(plane[(y-1)*stride+x+i])
			}
			dc = uint8((sum + size/2) >> shift)
		} else if hasLeft {
			for i := 0; i < size; i++ {
				sum += int(plane[(y+i)*stride+x-1])
			}
			dc = uint8((sum + size/2) >> shift)
		} else {
			dc = 128
		}
		for r := 0; r < size; r++ {
			row := dst[r*stride:]
			for c := 0; c < size; c++ {
				row[c] = dc
			}
		}
	case vp8VPred:
		for r := 0; r < size; r++ {
			row := dst[r*stride:]
			for c := 0; c < size; c++ {
				if hasTop {
					row[c] = plane[(y-1)*stride+x+c]
				} else {
					row[c] = 127
				}
			}
		}
	case vp8HPred:
		for r := 0; r < size; r++ {
			v := uint8(129)
			if hasLeft {
				v = plane[(y+r)*stride+x-1]
			}
			row := dst[r*stride:]
			for c := 0; c < size; c++ {
				row[c] = v
			}
		}
	case vp8TMPred:
		tl := int32(127)
		if hasTop && hasLeft {
			tl = int32(plane[(y-1)*stride+x-1])
		} else if !hasTop && hasLeft {
			tl = 127
		} else if hasTop && !hasLeft {
			tl = 129
		}
		for r := 0; r < size; r++ {
			lv := int32(129)
			if hasLeft {
				lv = int32(plane[(y+r)*stride+x-1])
			}
			row := dst[r*stride:]
			for c := 0; c < size; c++ {
				tv := int32(127)
				if hasTop {
					tv = int32(plane[(y-1)*stride+x+c])
				}
				row[c] = vp8ClampByte(lv + tv - tl)
			}
		}
	}
}

// vp8Avg2Int 计算两像素平均值(a+b+1)>>1
// 入参: a 首个像素值, b 第二个像素值
// 返回: uint8 四舍五入平均像素值
func vp8Avg2Int(a, b int32) uint8 {
	return uint8((a + b + 1) >> 1)
}

// vp8Avg3Int 计算三像素加权平均值(a+2*b+c+2)>>2
// 入参: a 左邻像素值, b 中心像素值, c 右邻像素值
// 返回: uint8 加权平均像素值
func vp8Avg3Int(a, b, c int32) uint8 {
	return uint8((a + 2*b + c + 2) >> 2)
}

// vp8PredictSub4x4 执行RFC 6386全部10种4x4子块帧内预测模式
// 入参: plane 亮度像素平面, stride 平面行步长, planeW 平面有效像素宽度, x 子块左上角X坐标, y 子块左上角Y坐标, mbTopY 所属宏块顶部Y坐标, mode 4x4子块帧内预测模式编号
func vp8PredictSub4x4(plane []uint8, stride, planeW, x, y, mbTopY, mode int) {
	var top [8]int32
	var left [4]int32
	tl := int32(127)
	if y == 0 {
		for i := 0; i < 8; i++ {
			top[i] = 127
		}
		tl = 127
	} else {
		for i := 0; i < 4; i++ {
			top[i] = int32(plane[(y-1)*stride+x+i])
		}
		if x > 0 {
			tl = int32(plane[(y-1)*stride+x-1])
		} else {
			tl = 129
		}
		subX := (x & 15) >> 2
		subY := (y & 15) >> 2
		if subX == 3 && subY > 0 {
			if mbTopY == 0 {
				for i := 4; i < 8; i++ {
					top[i] = 127
				}
			} else if x+4 < planeW {
				for i := 0; i < 4; i++ {
					top[4+i] = int32(plane[(mbTopY-1)*stride+x+4+i])
				}
			} else {
				fill := int32(plane[(mbTopY-1)*stride+planeW-1])
				for i := 4; i < 8; i++ {
					top[i] = fill
				}
			}
		} else if x+4 < planeW {
			for i := 0; i < 4; i++ {
				top[4+i] = int32(plane[(y-1)*stride+x+4+i])
			}
		} else {
			for i := 4; i < 8; i++ {
				top[i] = top[3]
			}
		}
	}
	if x == 0 {
		for i := 0; i < 4; i++ {
			left[i] = 129
		}
	} else {
		for i := 0; i < 4; i++ {
			left[i] = int32(plane[(y+i)*stride+x-1])
		}
	}
	dst := plane[y*stride+x:]
	switch mode {
	case vp8BDC:
		dc := uint8((top[0] + top[1] + top[2] + top[3] + left[0] + left[1] + left[2] + left[3] + 4) >> 3)
		for r := 0; r < 4; r++ {
			row := dst[r*stride:]
			row[0], row[1], row[2], row[3] = dc, dc, dc, dc
		}
	case vp8BTM:
		for r := 0; r < 4; r++ {
			row := dst[r*stride:]
			for c := 0; c < 4; c++ {
				row[c] = vp8ClampByte(left[r] + top[c] - tl)
			}
		}
	case vp8BVE:
		v0 := vp8Avg3Int(tl, top[0], top[1])
		v1 := vp8Avg3Int(top[0], top[1], top[2])
		v2 := vp8Avg3Int(top[1], top[2], top[3])
		v3 := vp8Avg3Int(top[2], top[3], top[4])
		for r := 0; r < 4; r++ {
			row := dst[r*stride:]
			row[0], row[1], row[2], row[3] = v0, v1, v2, v3
		}
	case vp8BHE:
		h0 := vp8Avg3Int(tl, left[0], left[1])
		h1 := vp8Avg3Int(left[0], left[1], left[2])
		h2 := vp8Avg3Int(left[1], left[2], left[3])
		h3 := vp8Avg3Int(left[2], left[3], left[3])
		hs := [4]uint8{h0, h1, h2, h3}
		for r := 0; r < 4; r++ {
			row := dst[r*stride:]
			v := hs[r]
			row[0], row[1], row[2], row[3] = v, v, v, v
		}
	case vp8BLD:
		var d [7]uint8
		d[0] = vp8Avg3Int(top[0], top[1], top[2])
		d[1] = vp8Avg3Int(top[1], top[2], top[3])
		d[2] = vp8Avg3Int(top[2], top[3], top[4])
		d[3] = vp8Avg3Int(top[3], top[4], top[5])
		d[4] = vp8Avg3Int(top[4], top[5], top[6])
		d[5] = vp8Avg3Int(top[5], top[6], top[7])
		d[6] = vp8Avg3Int(top[6], top[7], top[7])
		for r := 0; r < 4; r++ {
			row := dst[r*stride:]
			for c := 0; c < 4; c++ {
				row[c] = d[r+c]
			}
		}
	case vp8BRD:
		a, b, c, d, e := left[3], left[2], left[1], left[0], tl
		f, g, h, iv := top[0], top[1], top[2], top[3]
		p0 := vp8Avg3Int(a, b, c)
		p1 := vp8Avg3Int(b, c, d)
		p2 := vp8Avg3Int(c, d, e)
		p3 := vp8Avg3Int(d, e, f)
		p4 := vp8Avg3Int(e, f, g)
		p5 := vp8Avg3Int(f, g, h)
		p6 := vp8Avg3Int(g, h, iv)
		dst[0], dst[1], dst[2], dst[3] = p3, p4, p5, p6
		dst[stride], dst[stride+1], dst[stride+2], dst[stride+3] = p2, p3, p4, p5
		dst[2*stride], dst[2*stride+1], dst[2*stride+2], dst[2*stride+3] = p1, p2, p3, p4
		dst[3*stride], dst[3*stride+1], dst[3*stride+2], dst[3*stride+3] = p0, p1, p2, p3
	case vp8BVR:
		b, c, d, e := left[2], left[1], left[0], tl
		f, g, h, iv := top[0], top[1], top[2], top[3]
		r0 := dst
		r1 := dst[stride:]
		r2 := dst[2*stride:]
		r3 := dst[3*stride:]
		r0[0] = vp8Avg2Int(e, f)
		r0[1] = vp8Avg2Int(f, g)
		r0[2] = vp8Avg2Int(g, h)
		r0[3] = vp8Avg2Int(h, iv)
		r1[0] = vp8Avg3Int(d, e, f)
		r1[1] = vp8Avg3Int(e, f, g)
		r1[2] = vp8Avg3Int(f, g, h)
		r1[3] = vp8Avg3Int(g, h, iv)
		r2[0] = vp8Avg3Int(c, d, e)
		r2[1] = r0[0]
		r2[2] = r0[1]
		r2[3] = r0[2]
		r3[0] = vp8Avg3Int(b, c, d)
		r3[1] = r1[0]
		r3[2] = r1[1]
		r3[3] = r1[2]
	case vp8BVL:
		r0 := dst
		r1 := dst[stride:]
		r2 := dst[2*stride:]
		r3 := dst[3*stride:]
		r0[0] = vp8Avg2Int(top[0], top[1])
		r0[1] = vp8Avg2Int(top[1], top[2])
		r0[2] = vp8Avg2Int(top[2], top[3])
		r0[3] = vp8Avg2Int(top[3], top[4])
		r1[0] = vp8Avg3Int(top[0], top[1], top[2])
		r1[1] = vp8Avg3Int(top[1], top[2], top[3])
		r1[2] = vp8Avg3Int(top[2], top[3], top[4])
		r1[3] = vp8Avg3Int(top[3], top[4], top[5])
		r2[0] = r0[1]
		r2[1] = r0[2]
		r2[2] = r0[3]
		r2[3] = vp8Avg3Int(top[4], top[5], top[6])
		r3[0] = r1[1]
		r3[1] = r1[2]
		r3[2] = r1[3]
		r3[3] = vp8Avg3Int(top[5], top[6], top[7])
	case vp8BHD:
		a, b, c, d, e := left[3], left[2], left[1], left[0], tl
		f, g, h := top[0], top[1], top[2]
		r0 := dst
		r1 := dst[stride:]
		r2 := dst[2*stride:]
		r3 := dst[3*stride:]
		r0[0] = vp8Avg2Int(d, e)
		r0[1] = vp8Avg3Int(d, e, f)
		r0[2] = vp8Avg3Int(e, f, g)
		r0[3] = vp8Avg3Int(f, g, h)
		r1[0] = vp8Avg2Int(c, d)
		r1[1] = vp8Avg3Int(c, d, e)
		r1[2] = r0[0]
		r1[3] = r0[1]
		r2[0] = vp8Avg2Int(b, c)
		r2[1] = vp8Avg3Int(b, c, d)
		r2[2] = r1[0]
		r2[3] = r1[1]
		r3[0] = vp8Avg2Int(a, b)
		r3[1] = vp8Avg3Int(a, b, c)
		r3[2] = r2[0]
		r3[3] = r2[1]
	case vp8BHU:
		a, b, c, d := left[0], left[1], left[2], left[3]
		r0 := dst
		r1 := dst[stride:]
		r2 := dst[2*stride:]
		r3 := dst[3*stride:]
		r0[0] = vp8Avg2Int(a, b)
		r0[1] = vp8Avg3Int(a, b, c)
		r0[2] = vp8Avg2Int(b, c)
		r0[3] = vp8Avg3Int(b, c, d)
		r1[0] = r0[2]
		r1[1] = r0[3]
		r1[2] = vp8Avg2Int(c, d)
		r1[3] = vp8Avg3Int(c, d, d)
		r2[0] = r1[2]
		r2[1] = r1[3]
		r2[2] = uint8(d)
		r2[3] = uint8(d)
		r3[0], r3[1], r3[2], r3[3] = uint8(d), uint8(d), uint8(d), uint8(d)
	}
}

// decodeVP8KeyframeWithLimits 按指定上下文与资源上限解码RFC 6386 VP8关键帧及可选ALPH通道为预乘*image.RGBA
// 入参: ctx 取消上下文, data VP8块载荷字节切片, alph 可选ALPH块载荷字节切片, lim 规范化后的资源上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, error 帧头、限额、取消或分区解码错误
func decodeVP8KeyframeWithLimits(ctx context.Context, data, alph []byte, lim resolvedLimits) (*stdimg.RGBA, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) < 10 {
		return nil, fmt.Errorf("truncated vp8 header")
	}
	tag := uint32(data[0]) | (uint32(data[1]) << 8) | (uint32(data[2]) << 16)
	if tag&1 != 0 {
		return nil, fmt.Errorf("vp8 frame is not a keyframe")
	}
	if data[3] != 0x9D || data[4] != 0x01 || data[5] != 0x2A {
		return nil, fmt.Errorf("invalid vp8 keyframe start code")
	}
	width := int(binary.LittleEndian.Uint16(data[6:8]) & 0x3FFF)
	height := int(binary.LittleEndian.Uint16(data[8:10]) & 0x3FFF)
	if err := checkDecodeDimensionsWithLimits(width, height, lim); err != nil {
		return nil, err
	}
	firstPartSize := int(tag >> 5)
	if firstPartSize <= 0 || firstPartSize > len(data)-10 {
		return nil, fmt.Errorf("truncated vp8 first partition")
	}
	bd := newVP8BoolDecoder(data[10 : 10+firstPartSize])
	_ = bd.readBool(128)
	_ = bd.readBool(128)
	segEnabled := bd.readBool(128) != 0
	segUpdateMap := false
	segAbsDelta := false
	var segQDelta [4]int32
	segProbs := [3]uint8{255, 255, 255}
	if segEnabled {
		segUpdateMap = bd.readBool(128) != 0
		if bd.readBool(128) != 0 {
			segAbsDelta = bd.readBool(128) != 0
			for i := 0; i < 4; i++ {
				if bd.readBool(128) != 0 {
					segQDelta[i] = bd.readSigned(7)
				}
			}
			for i := 0; i < 4; i++ {
				if bd.readBool(128) != 0 {
					_ = bd.readSigned(6)
				}
			}
		}
		if segUpdateMap {
			for i := 0; i < 3; i++ {
				if bd.readBool(128) != 0 {
					segProbs[i] = uint8(bd.readLit(8))
				}
			}
		}
	}
	_ = bd.readBool(128)
	_ = bd.readLit(6)
	_ = bd.readLit(3)
	if bd.readBool(128) != 0 {
		if bd.readBool(128) != 0 {
			for i := 0; i < 4; i++ {
				if bd.readBool(128) != 0 {
					_ = bd.readSigned(6)
				}
			}
			for i := 0; i < 4; i++ {
				if bd.readBool(128) != 0 {
					_ = bd.readSigned(6)
				}
			}
		}
	}
	numPartitions := 1 << bd.readLit(2)
	partBase := 10 + firstPartSize
	partHeaderLen := (numPartitions - 1) * 3
	if partHeaderLen > len(data)-partBase {
		return nil, fmt.Errorf("truncated vp8 token partitions")
	}
	tokenDecs := make([]*vp8BoolDecoder, numPartitions)
	pOff := partBase + partHeaderLen
	for i := 0; i < numPartitions-1; i++ {
		sz := int(data[partBase+i*3]) | (int(data[partBase+i*3+1]) << 8) | (int(data[partBase+i*3+2]) << 16)
		if sz > len(data)-pOff {
			return nil, fmt.Errorf("truncated vp8 token partition %d", i)
		}
		tokenDecs[i] = newVP8BoolDecoder(data[pOff : pOff+sz])
		pOff += sz
	}
	tokenDecs[numPartitions-1] = newVP8BoolDecoder(data[pOff:])
	baseQI := int32(bd.readLit(7))
	var yDCDelta, y2DCDelta, y2ACDelta, uvDCDelta, uvACDelta int32
	if bd.readBool(128) != 0 {
		yDCDelta = bd.readSigned(4)
	}
	if bd.readBool(128) != 0 {
		y2DCDelta = bd.readSigned(4)
	}
	if bd.readBool(128) != 0 {
		y2ACDelta = bd.readSigned(4)
	}
	if bd.readBool(128) != 0 {
		uvDCDelta = bd.readSigned(4)
	}
	if bd.readBool(128) != 0 {
		uvACDelta = bd.readSigned(4)
	}
	_ = bd.readBool(128)
	var quants [4]vp8Quant
	for s := 0; s < 4; s++ {
		qi := baseQI
		if segEnabled {
			if segAbsDelta {
				qi = segQDelta[s]
			} else {
				qi += segQDelta[s]
			}
		}
		y2AC := vp8ACQLookup[vp8Clamp127(qi+y2ACDelta)] * 155 / 100
		if y2AC < 8 {
			y2AC = 8
		}
		uvDC := vp8DCQLookup[vp8Clamp127(qi+uvDCDelta)]
		if uvDC > 132 {
			uvDC = 132
		}
		quants[s] = vp8Quant{
			y1DC: vp8DCQLookup[vp8Clamp127(qi+yDCDelta)],
			y1AC: vp8ACQLookup[vp8Clamp127(qi)],
			y2DC: vp8DCQLookup[vp8Clamp127(qi+y2DCDelta)] * 2,
			y2AC: y2AC,
			uvDC: uvDC,
			uvAC: vp8ACQLookup[vp8Clamp127(qi+uvACDelta)],
		}
	}
	coeffProbs := vp8DefaultCoeffProbs
	for t := 0; t < 4; t++ {
		for b := 0; b < 8; b++ {
			for c := 0; c < 3; c++ {
				for k := 0; k < 11; k++ {
					if bd.readBool(vp8CoeffUpdateProbs[t][b][c][k]) != 0 {
						coeffProbs[t][b][c][k] = uint8(bd.readLit(8))
					}
				}
			}
		}
	}
	mbNoSkip := bd.readBool(128) != 0
	probSkipFalse := uint8(0)
	if mbNoSkip {
		probSkipFalse = uint8(bd.readLit(8))
	}
	if bd.eof() {
		return nil, fmt.Errorf("truncated vp8 header")
	}
	mbCols := (width + 15) >> 4
	mbRows := (height + 15) >> 4
	mbCount64, ok := mulUint64(uint64(mbCols), uint64(mbRows))
	if !ok {
		return nil, fmt.Errorf("vp8 macroblock grid overflow")
	}
	remFirstPart := len(bd.data) - bd.pos
	if mbCount64 > (uint64(remFirstPart)+8)*4 {
		return nil, fmt.Errorf("truncated vp8 first partition")
	}
	yBytes64, ok1 := mulUint64(mbCount64, 256)
	uvBytes64, ok2 := mulUint64(mbCount64, 64)
	if !ok1 || !ok2 || yBytes64 > uint64(math.MaxInt) || (lim.checkMemory && (yBytes64 > lim.maxMemory || uvBytes64 > lim.maxMemory/2 || yBytes64+uvBytes64*2 > lim.maxMemory)) {
		return nil, fmt.Errorf("%w: vp8 plane buffer exceeds limit", ErrLimitExceeded)
	}
	yStride := mbCols * 16
	uvStride := mbCols * 8
	yPlane := make([]uint8, int(yBytes64))
	uPlane := make([]uint8, int(uvBytes64))
	vPlane := make([]uint8, int(uvBytes64))
	aboveBMode := make([]int, mbCols*4)
	aboveY2NZ := make([]int, mbCols)
	aboveYNZ := make([]int, mbCols*4)
	aboveUNZ := make([]int, mbCols*2)
	aboveVNZ := make([]int, mbCols*2)
	for mbY := 0; mbY < mbRows; mbY++ {
		if mbY&15 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		td := tokenDecs[mbY%numPartitions]
		leftBMode := [4]int{}
		leftY2NZ := 0
		leftYNZ := [4]int{}
		leftUNZ := [2]int{}
		leftVNZ := [2]int{}
		for mbX := 0; mbX < mbCols; mbX++ {
			segID := 0
			if segEnabled && segUpdateMap {
				if bd.readBool(segProbs[0]) == 0 {
					if bd.readBool(segProbs[1]) != 0 {
						segID = 1
					}
				} else {
					if bd.readBool(segProbs[2]) == 0 {
						segID = 2
					} else {
						segID = 3
					}
				}
			}
			skipCoeff := false
			if mbNoSkip {
				skipCoeff = bd.readBool(probSkipFalse) != 0
			}
			yMode := bd.readTree(vp8KFYModeTree[:], vp8KFYModeProbs[:])
			var bModes [16]int
			if yMode == vp8BPred {
				for sy := 0; sy < 4; sy++ {
					for sx := 0; sx < 4; sx++ {
						var aboveM, leftM int
						if sy == 0 {
							aboveM = aboveBMode[mbX*4+sx]
						} else {
							aboveM = bModes[(sy-1)*4+sx]
						}
						if sx == 0 {
							leftM = leftBMode[sy]
						} else {
							leftM = bModes[sy*4+sx-1]
						}
						m := bd.readTree(vp8BModeTree[:], vp8KFBModeProbs[aboveM][leftM][:])
						bModes[sy*4+sx] = m
					}
				}
				for i := 0; i < 4; i++ {
					aboveBMode[mbX*4+i] = bModes[12+i]
					leftBMode[i] = bModes[i*4+3]
				}
			} else {
				bm := vp8BDC
				switch yMode {
				case vp8VPred:
					bm = vp8BVE
				case vp8HPred:
					bm = vp8BHE
				case vp8TMPred:
					bm = vp8BTM
				}
				for i := 0; i < 4; i++ {
					aboveBMode[mbX*4+i] = bm
					leftBMode[i] = bm
				}
			}
			uvMode := bd.readTree(vp8UVModeTree[:], vp8KFUVModeProbs[:])
			q := &quants[segID]
			var y2DCs [16]int32
			if yMode != vp8BPred {
				vp8PredictSquare(yPlane, yStride, mbX*16, mbY*16, 16, yMode)
				if !skipCoeff {
					var y2Raw [16]int32
					nz := vp8DecodeCoeffBlock(td, &coeffProbs, 1, 0, aboveY2NZ[mbX]+leftY2NZ, q.y2DC, q.y2AC, &y2Raw)
					aboveY2NZ[mbX] = nz
					leftY2NZ = nz
					if nz != 0 {
						vp8IWHT4x4(&y2Raw, &y2DCs)
					}
				} else {
					aboveY2NZ[mbX] = 0
					leftY2NZ = 0
				}
			}
			for sy := 0; sy < 4; sy++ {
				for sx := 0; sx < 4; sx++ {
					bx := mbX*16 + sx*4
					by := mbY*16 + sy*4
					if yMode == vp8BPred {
						vp8PredictSub4x4(yPlane, yStride, yStride, bx, by, mbY*16, bModes[sy*4+sx])
					}
					if !skipCoeff {
						var coeffs [16]int32
						planeType := 0
						startIdx := 1
						if yMode == vp8BPred {
							planeType = 3
							startIdx = 0
						} else {
							coeffs[0] = y2DCs[sy*4+sx]
						}
						nz := vp8DecodeCoeffBlock(td, &coeffProbs, planeType, startIdx, aboveYNZ[mbX*4+sx]+leftYNZ[sy], q.y1DC, q.y1AC, &coeffs)
						aboveYNZ[mbX*4+sx] = nz
						leftYNZ[sy] = nz
						if nz != 0 || coeffs[0] != 0 {
							vp8IDCT4x4(&coeffs, yPlane[by*yStride+bx:], yStride)
						}
					} else {
						aboveYNZ[mbX*4+sx] = 0
						leftYNZ[sy] = 0
					}
				}
			}
			vp8PredictSquare(uPlane, uvStride, mbX*8, mbY*8, 8, uvMode)
			vp8PredictSquare(vPlane, uvStride, mbX*8, mbY*8, 8, uvMode)
			for sy := 0; sy < 2; sy++ {
				for sx := 0; sx < 2; sx++ {
					ux := mbX*8 + sx*4
					uy := mbY*8 + sy*4
					if !skipCoeff {
						var coeffs [16]int32
						nz := vp8DecodeCoeffBlock(td, &coeffProbs, 2, 0, aboveUNZ[mbX*2+sx]+leftUNZ[sy], q.uvDC, q.uvAC, &coeffs)
						aboveUNZ[mbX*2+sx] = nz
						leftUNZ[sy] = nz
						if nz != 0 {
							vp8IDCT4x4(&coeffs, uPlane[uy*uvStride+ux:], uvStride)
						}
					} else {
						aboveUNZ[mbX*2+sx] = 0
						leftUNZ[sy] = 0
					}
				}
			}
			for sy := 0; sy < 2; sy++ {
				for sx := 0; sx < 2; sx++ {
					vx := mbX*8 + sx*4
					vy := mbY*8 + sy*4
					if !skipCoeff {
						var coeffs [16]int32
						nz := vp8DecodeCoeffBlock(td, &coeffProbs, 2, 0, aboveVNZ[mbX*2+sx]+leftVNZ[sy], q.uvDC, q.uvAC, &coeffs)
						aboveVNZ[mbX*2+sx] = nz
						leftVNZ[sy] = nz
						if nz != 0 {
							vp8IDCT4x4(&coeffs, vPlane[vy*uvStride+vx:], uvStride)
						}
					} else {
						aboveVNZ[mbX*2+sx] = 0
						leftVNZ[sy] = 0
					}
				}
			}
			if bd.eof() || td.eof() {
				return nil, fmt.Errorf("truncated vp8 bitstream")
			}
		}
	}
	var alphaPlane []uint8
	if len(alph) > 0 {
		var aerr error
		alphaPlane, aerr = decodeWebPAlphaWithLimits(ctx, alph, width, height, lim)
		if aerr != nil {
			return nil, aerr
		}
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, width, height))
	for y := 0; y < height; y++ {
		if y&255 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		dstRow := dst.Pix[y*dst.Stride:]
		yRow := yPlane[y*yStride:]
		uRow := uPlane[(y>>1)*uvStride:]
		vRow := vPlane[(y>>1)*uvStride:]
		for x := 0; x < width; x++ {
			c := int32(yRow[x]) - 16
			d := int32(uRow[x>>1]) - 128
			e := int32(vRow[x>>1]) - 128
			r := vp8ClampByte((298*c + 409*e + 128) >> 8)
			g := vp8ClampByte((298*c - 100*d - 208*e + 128) >> 8)
			b := vp8ClampByte((298*c + 516*d + 128) >> 8)
			a := uint8(255)
			if alphaPlane != nil {
				a = alphaPlane[y*width+x]
				r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
			}
			o := x * 4
			dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = r, g, b, a
		}
	}
	return dst, nil
}

// readBits 从VP8L位流低位优先读取n个比特
// 入参: n 待读取比特位数
// 返回: uint32 读取到的无符号位值
func (br *vp8lBitReader) readBits(n uint) uint32 {
	if n == 0 {
		return 0
	}
	for br.bitCnt < n {
		if br.pos >= len(br.data) {
			br.eof = true
			break
		}
		br.bitBuf |= uint64(br.data[br.pos]) << br.bitCnt
		br.pos++
		br.bitCnt += 8
	}
	if br.bitCnt < n {
		br.eof = true
		br.bitBuf = 0
		br.bitCnt = 0
		return 0
	}
	v := uint32(br.bitBuf & ((uint64(1) << n) - 1))
	br.bitBuf >>= n
	br.bitCnt -= n
	return v
}

// remBits 返回VP8L位流中剩余可读的总比特数
// 返回: uint64 剩余可读比特总数
func (br *vp8lBitReader) remBits() uint64 {
	if br.eof {
		return 0
	}
	return uint64(len(br.data)-br.pos)*8 + uint64(br.bitCnt)
}

// decode 从VP8L位流沿Huffman二叉树解码单个符号
// 入参: br VP8L位读取器
// 返回: int32 解码后的符号值, error 空树、截断或损坏位流错误
func (t *vp8lHuffTree) decode(br *vp8lBitReader) (int32, error) {
	if t.single {
		return t.symbol, nil
	}
	if len(t.nodes) == 0 {
		return 0, fmt.Errorf("empty vp8l huffman tree")
	}
	cur := int32(0)
	for {
		n := t.nodes[cur]
		if n.symbol >= 0 {
			return n.symbol, nil
		}
		bit := br.readBits(1)
		if br.eof {
			return 0, fmt.Errorf("truncated vp8l huffman stream")
		}
		if bit == 0 {
			cur = n.left
		} else {
			cur = n.right
		}
		if cur < 0 || int(cur) >= len(t.nodes) {
			return 0, fmt.Errorf("corrupt vp8l huffman stream")
		}
	}
}

// readBool 按指定概率解码单个VP8布尔算术位
// 入参: prob 0比特先验概率(0-255)
// 返回: uint32 解码后的布尔位（0或1）
func (d *vp8BoolDecoder) readBool(prob uint8) uint32 {
	split := 1 + (((d.rng - 1) * uint32(prob)) >> 8)
	bigSplit := split << 8
	var bit uint32
	if d.val >= bigSplit {
		bit = 1
		d.rng -= split
		d.val -= bigSplit
	} else {
		bit = 0
		d.rng = split
	}
	for d.rng < 128 {
		d.rng <<= 1
		d.val <<= 1
		d.bitCnt++
		if d.bitCnt == 8 {
			d.bitCnt = 0
			if d.pos < len(d.data) {
				d.val |= uint32(d.data[d.pos])
				d.pos++
			} else {
				d.eofBytes++
			}
		}
	}
	return bit
}

// eof 判断VP8布尔算术解码器是否已越过输入末尾持续空读
// 返回: bool 超尾空读超过容限时返回true
func (d *vp8BoolDecoder) eof() bool {
	return d.eofBytes > 2
}

// readLit 读取n位等概率无符号整数字面量
// 入参: n 待读取比特位数
// 返回: uint32 解码后的无符号整数值
func (d *vp8BoolDecoder) readLit(n int) uint32 {
	var v uint32
	for i := 0; i < n; i++ {
		v = (v << 1) | d.readBool(128)
	}
	return v
}

// readSigned 读取n位数值与1位符号组成的有符号整数
// 入参: n 绝对值部分比特位数
// 返回: int32 解码后的有符号整数值
func (d *vp8BoolDecoder) readSigned(n int) int32 {
	v := int32(d.readLit(n))
	if d.readBool(128) != 0 {
		return -v
	}
	return v
}

// readTree 沿VP8符号决策树与对应概率数组解码叶节点符号值
// 入参: tree VP8二叉决策树数组, probs 节点分支概率数组
// 返回: int 解码后的叶节点符号值
func (d *vp8BoolDecoder) readTree(tree []int8, probs []uint8) int {
	i := int8(0)
	for {
		if d.readBool(probs[i>>1]) != 0 {
			i = tree[i+1]
		} else {
			i = tree[i]
		}
		if i <= 0 {
			return int(-i)
		}
	}
}
