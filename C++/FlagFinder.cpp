/* > _ <
⣽⣿⢣⣿⡟⣽⣿⣿⠃⣲⣿⣿⣸⣷⡻⡇⣿⣿⢇⣿⣿⣿⣏⣎⣸⣦⣠⡞⣾⢧⣿⣿
⣿⡏⣿⡿⢰⣿⣿⡏⣼⣿⣿⡏⠙⣿⣿⣤⡿⣿⢸⣿⣿⢟⡞⣰⣿⣿⡟⣹⢯⣿⣿⣿
⡿⢹⣿⠇⣿⣿⣿⣸⣿⣿⣿⣿⣦⡈⠻⣿⣿⣮⣿⣿⣯⣏⣼⣿⠿⠏⣰⡅⢸⣿⣿⣿
⡀⣼⣿⢰⣿⣿⣇⣿⣿⡿⠛⠛⠛⠛⠄⣘⣿⣿⣿⣿⣿⣿⣶⣿⠿⠛⢾⡇⢸⣿⣿⣿
⠄⣿⡟⢸⣿⣿⢻⣿⣿⣷⣶⣾⣿⣿⣿⣿⣿⣿⣿⣿⣿⡋⠉⣠⣴⣾⣿⡇⣸⣿⣿⡏
⠄⣿⡇⢸⣿⣿⢸⢻⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣿⣄⠘⢿⣿⠏⠄⣿⣿⣿⣹
⠄⢻⡇⢸⣿⣿⠸⣿⣿⣿⣿⣿⣿⠿⠿⢿⣿⣿⣿⣿⣿⣿⣿⣦⣼⠃⠄⢰⣿⣿⢯⣿
⠄⢸⣿⢸⣿⣿⡄⠙⢿⣿⣿⡿⠁⠄⠄⠄⠄⠉⣿⣿⣿⣿⣿⣿⡏⠄⢀⣾⣿⢯⣿⣿
⣾⣸⣿⠄⣿⣿⡇⠄⠄⠙⢿⣀⠄⠄⠄⠄⠄⣰⣿⣿⣿⣿⣿⠟⠄⠄⣼⡿⢫⣻⣿⣿
⣿⣿⣿⠄⢸⣿⣿⠄⠄⠄⠄⠙⠿⣷⣶⣤⣴⣿⠿⠿⠛⠉⠄⠄ ⢸⣿⣿⣿⣿⠃⠄
*/

#include <fstream>
#include <filesystem>
#include <bits/stdc++.h>
#include <chrono>
/*
#include <iostream>
#include <string>
#include <map
>*/
extern "C" {
    //#include <libswresample/swresample.h>
    //#include <libavdevice/avdevice.h>
    #include <libavformat/avformat.h>
    #include <libswscale/swscale.h>
    #include <libavcodec/avcodec.h>
    #include <libavutil/imgutils.h>
    #include <libavutil/avutil.h>
}
using namespace std;


// preparing for MP4 magic
AVFormatContext* fmt_ctx = nullptr;
const AVCodec* codec;
AVCodecContext* codec_ctx;

//preparing for file making
string name = "video.mp4";
string filename = "";

// making type for RGB && making overloads for it
struct RGB { // RGB type
    int r, g, b;
};
bool operator==(const RGB& a, const RGB& b) {
    return a.r == b.r && a.g == b.g && a.b == b.b;
}
struct RGBHash {
    size_t operator()(const RGB& c) const {
        return (c.r << 16) | (c.g << 8) | c.b;
    }
};
bool operator<(const RGB& a, const RGB& b) {
    if (a.r != b.r) return a.r < b.r;
    if (a.g != b.g) return a.g < b.g;
    return a.b < b.b;
}

// preparing for logicks
long long ind = -1;
unordered_map<RGB, long long, RGBHash> boofer;
unordered_map<RGB, long long, RGBHash> current;
long long changes = 0;
uint8_t *p1, *p2;
RGB a = {0, 0, 0};
RGB b = {0, 0, 0};
long long width, height, s, ttt = 0;
long long h = 0, m = 0, sec = 0;
long double fps = 0.0;
long long abc(long long i) {if (i < 0) return -i; return i;}


int main() {
    for (auto &video:filesystem::directory_iterator("../input")) { // go through the "input" && find files
        if (video.is_regular_file() && (video.path().extension() == ".mp4"
            || video.path().extension() == ".mkv")) { // if file is file && file is MP4 or MKV
            name = video.path().filename().string(); // get name

            //auto start = std::chrono::steady_clock::now();


            /*
             *time
            **O(l*k*S), l = cadres.per.sec*time, k = map time S <= k <= 2, S = s of cadre
            O(F*S + F*K*log(K))
            F - number of frames
            S - number of pixels in frame
            K - number of different colours
            */

            int ret = avformat_open_input(&fmt_ctx,("../input/"+name).c_str(),nullptr,nullptr); // fmt_ctx fuller && open file
            // check ret
            if (ret < 0) {
                cout << "Can't open " << name << '\n';
                continue;
            }

            avformat_find_stream_info(fmt_ctx, nullptr); // open file as stream
            for (int i = 0; i < fmt_ctx->nb_streams; i++) { // searching for streams
                if (fmt_ctx->streams[i]->codecpar->codec_type == AVMEDIA_TYPE_VIDEO) { // if stream[i] - video stream
                    ind = i; // save video stream index
                    codec = avcodec_find_decoder(fmt_ctx->streams[i]->codecpar->codec_id); // find code for this stream
                    break; // go out
                }
            }
            codec_ctx = avcodec_alloc_context3(codec); // find code for unpacking from codec
            avcodec_parameters_to_context(codec_ctx, fmt_ctx->streams[ind]->codecpar); // open codec
            avcodec_open2(codec_ctx, codec, nullptr); // open codec 2


            //making output file for this video
            filename = name;
            filename.erase(filename.size()-4);
            ofstream file("../output/" + filename + ".txt"); // make file for output
            file << name << " found flags:\n"; // first line
            file.flush();

            fps = av_q2d(fmt_ctx->streams[ind]->avg_frame_rate); // fps
            width = fmt_ctx->streams[ind]->codecpar->width; // width
            height = fmt_ctx->streams[ind]->codecpar->height; // heigth
            s = width*height; // area
            AVPacket* packet = av_packet_alloc(); // packet (for unpacked frames)
            AVFrame* frame_current = av_frame_alloc(); // current frame

            // make RGB containers for frames
            AVFrame* rgb_frame_boofer = av_frame_alloc();
            av_image_alloc(rgb_frame_boofer->data, rgb_frame_boofer->linesize, width, height, AV_PIX_FMT_RGB24, 1);
            AVFrame* rgb_frame_current = av_frame_alloc();
            av_image_alloc(rgb_frame_current->data, rgb_frame_current->linesize, width, height, AV_PIX_FMT_RGB24, 1);
            // Frame -> RGB converter
            SwsContext* sws_ctx = sws_getContext(
                width, height, (AVPixelFormat)codec_ctx->pix_fmt,
                width, height, AV_PIX_FMT_RGB24,
                SWS_BILINEAR,
                nullptr, nullptr, nullptr
            );




            while (av_read_frame(fmt_ctx, packet) >= 0) { // look over frames of this video
                if (packet->stream_index == ind) { // if there is a packet read
                    avcodec_send_packet(codec_ctx, packet); // have this packet
                    while (avcodec_receive_frame(codec_ctx, frame_current) >= 0) { // if there is a frame in packet -> read it
                        ttt++;
                        if (ttt%3 != 0) continue;
                        if (sec == 0) {
                            // unpack frame to RGB-version
                            sws_scale(
                                sws_ctx,
                                frame_current->data,
                                frame_current->linesize,
                                0, height,
                                rgb_frame_boofer->data,
                                rgb_frame_boofer->linesize
                            );
                            // compare
                            for (int i = 0; i < height; i++) {
                                for (int j = 0; j < width; j++) {
                                    p2 = rgb_frame_boofer->data[0]+i*rgb_frame_boofer->linesize[0]+j*3; // pixel_boofer
                                    b = {p2[0], p2[1], p2[2]}; // RGb-version of pixel_boofer
                                    current[b]++; // ++ this colour of pixels
                                }
                            }
                            sec++;
                            continue;
                        }

                        // unpack frame to RGB-version
                        sws_scale(
                            sws_ctx,
                            frame_current->data,
                            frame_current->linesize,
                            0, height,
                            rgb_frame_current->data,
                            rgb_frame_current->linesize
                        );
                        // compare 2 frames
                        for (int i = 0; i < height; i++) {
                            for (int j = 0; j < width; j += 2) {
                                p1 = rgb_frame_current->data[0]+i*rgb_frame_current->linesize[0]+j*3; // pixel_current
                                p2 = rgb_frame_boofer->data[0]+i*rgb_frame_boofer->linesize[0]+j*3; // pixel_boofer
                                a = {p1[0], p1[1], p1[2]}; // RGb-version of pixel_current
                                b = {p2[0], p2[1], p2[2]}; // RGb-version of pixel_boofer

                                if ((a.r != b.r) || (a.g != b.g) || (a.b != b.b)) changes++; // pixel changed => changes++
                                current[a]++; // ++ this colour of pixels

                                // current -> boofer
                                p2[0] = p1[0];
                                p2[1] = p1[1];
                                p2[2] = p1[2];
                            }
                        }
                        // make verdict
                        if (changes*2 >= s/2) { // if canged pixels >= 1/2 of all S
                            changes = 0;
                            // analyze for how many pixel of that type has been changed
                            for (auto &i:current) {
                                if (boofer.find(i.first) == boofer.end()) changes += i.second;
                                else changes += abc(i.second-boofer[i.first]);
                            }
                            for (auto &i:boofer) {
                                if (current.find(i.first) == current.end()) changes += i.second;
                            }
                            if (changes*4 >= s/2) {
                                long double t_sec = sec/fps;
                                m = int(round(t_sec))/60;
                                long long a_sec = int(round(t_sec))%60;
                                h = m/60;
                                m %= 60;
                                file << "Flag on " << h << " " << m << " " << a_sec << "\n";
                                //file.flush();
                            }
                        }
                        swap(boofer, current);
                        current.clear();
                        changes = 0;
                        sec++;
                    }
                }
                av_packet_unref(packet); // clear packet
            }


            file << "FININSHED";
            file.close(); // finish output file

            // clear meta-data
            av_packet_free(&packet);
            av_frame_free(&frame_current);
            av_freep(&rgb_frame_boofer->data[0]);
            av_frame_free(&rgb_frame_boofer);
            av_freep(&rgb_frame_current->data[0]);
            av_frame_free(&rgb_frame_current);
            sws_freeContext(sws_ctx);
            avcodec_free_context(&codec_ctx);
            avformat_close_input(&fmt_ctx);
            ind = -1;
            boofer.clear();
            current.clear();
            changes = 0;
            h = 0; m = 0; sec = 0;
            fps = 0.0;
            ttt = 0;
            //auto end = std::chrono::steady_clock::now();
            //std::chrono::duration<double> timer = end-start;
            //cout << "finished for:" << timer.count();
        }
    }
    return 0;
}
